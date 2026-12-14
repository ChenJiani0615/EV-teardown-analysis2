#!/usr/bin/env python3
"""表面特征发现（Surface Feature Discovery）执行器。

index/crop 只准备数据。vision_review.py 重放独立运行器签名的图像回执。
discovery-check 同时验证视觉覆盖与工程台账。旧 init/check 仅作诊断，probe 仅作周期咨询。
用法::

    py -3 surface_scan.py init  --out ledger.csv
    py -3 surface_scan.py probe --photo a.jpg --box 2280,1436,2792,1948
    py -3 surface_scan.py check --ledger ledger.csv

照片处理依赖 Pillow，probe 需要 numpy，签名验收需要 cryptography。
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import os
import secrets
import io
import vision_review
import sys
from pathlib import Path

# 九类接口面模板：只保留本次适用的行；无照片可用单行缺图记录。
SURFACE_CLASSES = [
    ("功率级-器件面", "裸片/模块/基板朝向冷却器的那个面"),
    ("功率级-冷板接触面", "冷板上与器件/TIM 贴合的那一面"),
    ("冷板-流道面", "冷板上面向冷却液的腔/槽/凸包面"),
    ("冷板-背面/结构面", "背向热源、与壳体或支架接触的面"),
    ("TIM 界面", "预成型条、膏、相变材料的可见残留与厚度线索"),
    ("密封面", "垫片/胶槽/止口所在面"),
    ("母排/端子面", "铜排表面、焊接或螺接区域"),
    ("壳体对合面与紧固点", "上/下盖板对合面、螺钉柱、压紧件落座面"),
    ("塑料件-嵌件/包胶面", "支架、连接器、绝缘件的嵌件与包胶面"),
]

VERDICTS = ["有特征", "无特征", "未查看", "缺图", "不适用"]
COLUMNS = [
    "接口面",
    "面向对象",
    "照片文件",
    "裁切框_原生像素",
    "判读结论",
    "特征形态",
    "节距_px",
    "是否周期性",
    "功能假设",
    "区分依据_缺什么",
    "备注",
]


def _die(msg: str, code: int = 2) -> None:
    print(f"[surface-scan] {msg}", file=sys.stderr)
    raise SystemExit(code)


def cmd_init(args) -> int:
    out = Path(args.out)
    if out.exists() and not args.force:
        _die(f"{out} 已存在；如需重建加 --force", 3)
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(COLUMNS)
        if args.no_photo:
            w.writerow(["全部接口面", "本次未提供照片", "", "", "缺图", "", "", "", "", "",
                        "本次未提供拆解照片，表面结论降级"])
        else:
            for cls, target in SURFACE_CLASSES:
                w.writerow([cls, target, "", "", "未查看", "", "", "", "", "", ""])
    print(f"[surface-scan] 已生成台账 {out}（{'无照片单行' if args.no_photo else str(len(SURFACE_CLASSES)) + ' 个接口面'}）")
    print("[surface-scan] 判读结论只允许：有特征 / 无特征 / 未查看 / 缺图 / 不适用")
    print("[surface-scan] 有特征：必须填 照片文件 + 裁切框_原生像素 + 特征形态")
    print("[surface-scan] 无特征：必须填 照片文件 + 裁切框_原生像素（证明真的看过）")
    return 0


def cmd_probe(args) -> int:
    try:
        import numpy as np
        from PIL import Image, ImageFilter
    except Exception as exc:  # pragma: no cover
        print(f"[surface-scan] 定量核查未执行（缺 Pillow/numpy：{exc}）")
        print("[surface-scan] 这不影响人工判读，但报告里必须说明定量核查未执行。")
        return 0

    photo = Path(args.photo)
    if not photo.exists():
        _die(f"照片不存在：{photo}", 4)
    try:
        x0, y0, x1, y1 = (int(v) for v in args.box.split(","))
    except Exception:
        _die("--box 需要 x0,y0,x1,y1（原生像素整数）", 5)

    im = Image.open(photo).convert("L")
    W, H = im.size
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(W, x1), min(H, y1)
    if x1 - x0 < 64 or y1 - y0 < 64:
        _die(f"裁切过小：{(x0, y0, x1, y1)}，至少 64x64 原生像素", 6)

    crop = im.crop((x0, y0, x1, y1))
    # (1) 去 JPEG DCT 块效应（4/5/8 px 整数倍）：sigma>=2 高斯，先抹掉再找周期性
    g = np.asarray(crop.filter(ImageFilter.GaussianBlur(args.deblock)), dtype=np.float64)
    # (2) 去照明梯度/暗角：大尺度低通估计背景后减掉。否则一个抖动渐晕的方差
    #     足以淹没真实纹理，自相关会被背景吃掉。
    bg = np.asarray(
        crop.filter(ImageFilter.GaussianBlur(args.detrend * max(crop.size))), dtype=np.float64
    )

    lag_min, lag_max = args.lag_min, args.lag_max
    h, w = g.shape
    win = np.outer(np.hanning(h), np.hanning(w))
    quad_stats = []  # 四象限的 (主周期, 取向, 强度)，用于空间平稳性检验

    def _peaks_of(sub, win_sub, lmax, r_min):
        """在 sub × win_sub 上求环均值归一化后的方向性峰。
        主裁切与四象限**必须共用同一口径**，否则象限检验会拿绝对 r 最大值的
        最小滞后（总是 lag_min）冒充"主峰"，造成稳定的假通过。"""
        hh, ww = sub.shape
        ss = sub * win_sub
        FF = np.fft.fft2(ss)
        RR = np.fft.fftshift(
            np.real(np.fft.ifft2(FF * np.conj(FF))) / (np.sum(win_sub ** 2) + 1e-12)
        )
        r0 = RR[hh // 2, ww // 2]
        if r0 <= 0:
            return [], r0
        Rq = RR / r0
        lim_q = min(lmax, hh // 2 - 2, ww // 2 - 2)
        if lim_q < lag_min + 8:
            return [], r0
        ry, rx = hh // 2, ww // 2
        rsum = np.zeros(lim_q + 2)
        rcnt = np.zeros(lim_q + 2)
        for dy in range(-lim_q, lim_q + 1):
            for dx in range(-lim_q, lim_q + 1):
                lg = float(np.hypot(dx, dy))
                if lg < lag_min or lg > lim_q:
                    continue
                k = int(round(lg))
                rsum[k] += Rq[ry + dy, rx + dx]
                rcnt[k] += 1
        rmean = np.where(rcnt >= 8, rsum / np.maximum(rcnt, 1), np.nan)
        valid = rmean[np.isfinite(rmean) & (rmean > 0)]
        floor = float(np.median(valid)) * 0.25 if valid.size else 1e-6
        out = []
        for dy in range(-lim_q, lim_q + 1):
            for dx in range(-lim_q, lim_q + 1):
                lg = float(np.hypot(dx, dy))
                if lg < lag_min or lg > lim_q:
                    continue
                k = int(round(lg))
                base = rmean[k]
                if not np.isfinite(base) or base <= 0:
                    continue
                rv = float(Rq[ry + dy, rx + dx])
                if rv < r_min:
                    continue
                out.append((rv / max(base, floor), rv, lg, float(np.degrees(np.arctan2(dy, dx)))))
        out.sort(key=lambda t: t[0], reverse=True)
        return out, r0

    a = g - bg
    aw = a * win
    # 循环自相关：R = ifft2(|FFT|^2) / sum(win^2)，零滞后在 [0,0]
    F = np.fft.fft2(aw)
    R = np.real(np.fft.ifft2(F * np.conj(F))) / (np.sum(win ** 2) + 1e-12)
    R = np.fft.fftshift(R)
    Rc = R[h // 2, w // 2]
    if Rc <= 0:
        _die("去趋势后裁切内无方差（纯色区域），无法做周期分析", 7)

    # 只在 lag_max 半径内取值。自相关本身随滞后衰减（尤其高斯去块后），
    # 纯噪声也会出现 r≈0.97 的"假峰"，因此必须按**半径环均值归一化**：
    # 各向同性衰减被除掉，只剩方向性周期峰才突出。
    # 内圈样本太少（环上只有几点）比值会爆到几千，因此只统计**环上样本>=8**的滞后。
    # 统计必须在**完整圆**上做：若只取 ±lag_max 的方块，最外圈被方边界截断，
    # 环上样本数骤降，会把接近 lag_max 的比值放大 2~3 倍，造出假的"大尺度周期"。
    max_lag_ok = min(lag_max, h // 2 - 2, w // 2 - 2)
    if max_lag_ok < lag_min + 10:
        _die(
            f"裁切太小：{w}x{h} 只能可靠搜索到 {max_lag_ok}px，而 lag_min={lag_min}；"
            "请放大裁切或调小 --lag-min",
            6,
        )
    peaks, _ = _peaks_of(a, win, max_lag_ok, args.r_min)
    keep = []
    for ratio, r, lag, ang in peaks:
        if all(abs(lag - l2) > max(3.0, 0.12 * l2) for _, _, l2, _ in keep):
            keep.append((ratio, r, lag, ang))
        if len(keep) >= 5:
            break

    # ---- 空间平稳性检验 ----
    # 真实的表面纹理是**空间平稳**的：同一个节距在整个裁切内都应可测。
    # 照明梯度、镜头渐晕、以及大尺度走刀方向造成的 1/f 型方向性偏置不是平稳的，
    # 它的"峰"会随搜索上限一起外移（把 --lag-max 从 240 拉到 480，峰跟着跑到 340）。
    # 因此对四个象限分别求主峰，比对周期一致性，作为"是否周期结构"的必要条件。
    # 注意：象限主峰必须用**与主裁切相同的归一化口径**，否则会退化成
    # "绝对 r 最大值 = 最小滞后"，四个象限都报 lag_min，离散度恒为 0%，瞬为假通过。
    for name_q, sub_q in (
        ("TL", a[: h // 2, : w // 2]),
        ("TR", a[: h // 2, w // 2 :]),
        ("BL", a[h // 2 :, : w // 2]),
        ("BR", a[h // 2 :, w // 2 :]),
    ):
        hh, ww = sub_q.shape
        qpeaks, _ = _peaks_of(sub_q, np.outer(np.hanning(hh), np.hanning(ww)), lag_max, args.r_min)
        if qpeaks:
            quad_stats.append((name_q, qpeaks[0][2], qpeaks[0][3], qpeaks[0][0]))

    print(f"[surface-scan] 照片 {photo.name}  {W}x{H}")
    print(f"[surface-scan] 裁切 {x0},{y0},{x1},{y1}  ({x1 - x0}x{y1 - y0} 原生像素)")
    print(
        f"[surface-scan] 去块 sigma={args.deblock}，去照明梯度 sigma={args.detrend * max(h, w):.0f}px，"
        f"搜索周期 {lag_min}-{lag_max} px"
    )
    print("[surface-scan] 前 5 个方向性周期峰（强度=环内峰/环均值，>=1.6 才算各向异性显著）：")
    for ratio, r, lag, ang in keep:
        print(f"    强度={ratio:.2f}  r={r:.3f}  周期={lag:.0f}px  取向={ang:+.0f}deg")
    # 峰是否贴住搜索上限：真实纹理的周期由实物决定，不会随 --lag-max 变化；
    # 1/f 型方向性偏置的峰永远贴在上限上。这是最便宜也最有效的伪影自诊断。
    edge_hit = any(lag > 0.92 * max_lag_ok for _, _, lag, _ in keep[:3])
    if edge_hit:
        print(
            f"[surface-scan] ⚠ 首峰贴近搜索上限（{max_lag_ok}px 的 92%）。请把 --lag-max 加倍重跑："
            "若首峰的周期随之外移、强度反而升高，则该峰是**大尺度方向性梯度/照明偏置**，"
            "不是表面周期纹理，不得计入特征。"
        )
    stationarity = None  # None=无信息量；True=通过；False=不通过
    if quad_stats:
        lags = [q[1] for q in quad_stats]
        med = float(np.median(lags))
        detail = "  ".join(f"{n}:{lg:.0f}px@{ang:+.0f}deg/{q:.2f}" for n, lg, ang, q in quad_stats)
        print(f"[surface-scan] 象限主峰：{detail}")
        # 若象限里多数峰本身不显著（强度 < ratio_min），平稳性检验无信息量，
        # 不得据此得出「一致」或「不一致」的结论。
        sig_q = [q for q in quad_stats if q[3] >= args.ratio_min]
        if len(sig_q) < 3:
            print(
                f"[surface-scan] 象限主峰仅 {len(sig_q)}/4 达到强度阈值，"
                "平稳性检验无信息量（不得当作「纹理存在」或「纹理不存在」的证据）。"
            )
        else:
            # 用**众数聚簇**而不是最大-最小离散度：真实规则的交叉纹理会有一个
            # 稳健主簇（≥40% 象限落在同一周期附近），单个象限被照明/反光带偏是常态。
            # 若改用 max-min，连已知 48px 菱形合成图也会被判「不一致」（假阴性）。
            tol = 0.25 * med if med > 0 else 1.0
            best_cluster = []
            for ref in lags:
                grp = [lg for lg in lags if abs(lg - ref) <= tol]
                if len(grp) > len(best_cluster):
                    best_cluster = grp
            cluster_spread = (
                (max(best_cluster) - min(best_cluster)) / med
                if best_cluster and med > 0
                else 1.0
            )
            if len(best_cluster) >= 3 and cluster_spread <= 0.25:
                stationarity = True
                print(
                    f"[surface-scan] 平稳性检验通过：{len(best_cluster)}/4 象限主峰落在 {med:.0f}px "
                    f"附近（簇内离散度 {cluster_spread * 100:.0f}%），与周期性纹理相容。"
                    "但这只能证明「像纹理」，不能证明「是设计特征」或「有该功能」。"
                )
            else:
                stationarity = False
                reason = (
                    f"最大一致簇仅 {len(best_cluster)}/4"
                    if len(best_cluster) < 3
                    else f"簇内离散度 {cluster_spread * 100:.0f}% > 25%"
                )
                print(
                    f"[surface-scan] ⚠ 平稳性检验不通过（{reason}）："
                    "真实表面纹理是空间平稳的，周期应在多数象限一致。不一致说明该峰由"
                    "**大尺度照明/走刀方向偏置**主导，不足以判定存在规则纹理。"
                )

    strong = [p for p in keep if p[0] >= args.ratio_min]
    if strong and stationarity is False:
        print(
            "[surface-scan] 咨询结论：检出方向性集中，但**未通过平稳性检验**——"
            "更可能是大尺度方向性偏置或成影伪影，不是可判定的表面周期纹理。"
            "若要主张存在纹理，需换侧光/低角度近拍重新取证。"
        )
        strong = []
    elif strong and edge_hit:
        print(
            "[surface-scan] 咨询结论：检出方向性集中，但首峰贴住搜索上限，无法与 1/f "
            "型大尺度偏置区分。请把 --lag-max 加倍重跑：若周期随之外移且强度升高，"
            "则不是表面周期纹理。产物不得据此计入特征。"
        )
        strong = []
    if strong:
        print(
            f"[surface-scan] 咨询结论：检出 {len(strong)} 个各向异性周期峰（强度>="
            f"{args.ratio_min}），形态与功能仍需人工判读（脚本不命名纹理）"
        )
        # 取向聚簇：仅作提示，不作定性。单向条带在实物上多为拉丝/铣削走刀痕。
        angs = sorted((p[3] % 180.0) for p in strong)
        clusters = []
        for a in angs:
            if not clusters or min(abs(a - c) for c in clusters) > 15.0:
                clusters.append(a)
        print(f"[surface-scan] 取向聚簇：{len(clusters)} 组（约 " + "/".join(f"{c:.0f}deg" for c in clusters) + "）")
        if len(clusters) <= 2:
            print(
                "[surface-scan] 提示：单向/双向条带 —— 实物上常见于拉丝、铣削或磨削走刀痕，"
                "默认按**加工痕迹**处理；只有当条带同时满足「节距稳定、覆盖整个功能面、"
                "与邻近未加工面形成明确分界」三条时才可提出设计意图假设，并写入区分依据。"
            )
        else:
            print(
                "[surface-scan] 提示：多方向交叉纹理 —— 不排除是模具/辊压成形的规则结构，"
                "但仍需与加工痕迹区分（看是否局限于功能面、是否与流道或 TIM 边界对齐）。"
            )
    else:
        print(
            "[surface-scan] 咨询结论：未检出可信的方向性周期结构（可能真是平面／纹理由随机"
            "磨损主导／纹理超出可分辨范围／拍摄光照不足）。不得据此断言「没有该特征」，"
            "只能记为「本次裁切未见」。"
        )
    print("[surface-scan] 注意：同一裁切请务必再取一处**已知无特征**的区域做对照；")
    print("[surface-scan] 若对照区也出现同周期同取向的峰，判为成像/压缩伪影，不是表面特征。")
    return 0


def cmd_check(args) -> int:
    ledger = Path(args.ledger)
    if not ledger.exists():
        _die(f"台账不存在：{ledger}", 3)
    rows = list(csv.DictReader(ledger.open(encoding="utf-8-sig")))
    if not rows:
        _die("台账为空", 3)

    problems = []
    degraded = []
    seen = {}
    for idx, r in enumerate(rows, 2):
        cls = (r.get("接口面") or "").strip()
        verdict = (r.get("判读结论") or "").strip()
        photo = (r.get("照片文件") or "").strip()
        box = (r.get("裁切框_原生像素") or "").strip()
        shape = (r.get("特征形态") or "").strip()
        seen[cls] = verdict or "未查看"

        if verdict not in VERDICTS:
            problems.append(f"第{idx}行 {cls}: 判读结论非法（{verdict!r}）")
            continue
        if verdict == "未查看":
            problems.append(f"第{idx}行 {cls}: 仍是 未查看 —— 应判读或写明缺图/不适用")
            continue
        if verdict in ("缺图", "不适用"):
            if not (r.get("备注") or "").strip():
                problems.append(f"第{idx}行 {cls}: {verdict} 须在备注写原因")
            degraded.append(cls)
            continue
        if not photo:
            problems.append(f"第{idx}行 {cls}: {verdict} 但未写照片文件（无法核验真的看过）")
        else:
            photo_path = Path(photo)
            if not photo_path.is_absolute():
                photo_path = ledger.parent / photo_path
            if not photo_path.is_file():
                problems.append(f"第{idx}行 {cls}: 照片不存在：{photo_path}")
            elif box:
                try:
                    from PIL import Image
                    xy = [int(v.strip()) for v in box.split(",")]
                    with Image.open(photo_path) as im:
                        w, h = im.size
                    if len(xy) != 4 or not (0 <= xy[0] < xy[2] <= w and 0 <= xy[1] < xy[3] <= h):
                        raise ValueError("坐标超出照片范围或宽高非正")
                except (ValueError, OSError, ImportError) as exc:
                    problems.append(f"第{idx}行 {cls}: 裁切框无效：{exc}")
        if not box:
            problems.append(f"第{idx}行 {cls}: {verdict} 但未写裁切框_原生像素")
        if verdict == "有特征" and not shape:
            problems.append(f"第{idx}行 {cls}: 有特征但未写特征形态")

    have_feature = any(v == "有特征" for v in seen.values())
    have_negative = any(v == "无特征" for v in seen.values())
    if not have_negative and have_feature:
        problems.append(
            "全部判为有特征、没有任何 无特征 记录 —— 说明对照面没看，"
            "无法排除把加工痕迹当成设计特征"
        )

    print(f"[surface-scan] 台账 {ledger}：{len(rows)} 行")
    for c, _ in SURFACE_CLASSES:
        print(f"    {c:<14} {seen.get(c, '缺行')}")

    if problems:
        print(f"\n[surface-scan] 不合格（{len(problems)} 项），不得进入出表阶段：")
        for p in problems:
            print("  - " + p)
        return 1

    print("\n[surface-scan] 旧台账格式合格，未验证视觉输入，不可作为交付验收。" +
          (f" {len(degraded)} 面缺图/不适用，报告须限制相关结论。" if degraded else ""))
    return 0


# Finding Discovery v1: local evidence only; deterministic inventory and checks.
# Original surface_scan init/probe/check remain available for historical reports.
PHOTO_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
PHOTO_FIELDS = ["Photo ID","Path","SHA256","Width","Height","Status","Record IDs","View","Reason"]
DISC_SURFACE_FIELDS = COLUMNS + ["Surface ID","Record IDs","Photo ID"]
PATH_FIELDS = ["Path ID","Domain","Status","Nodes and interfaces","Photo IDs","Evidence","Alternative","Missing or validation"]
FINDING_FIELDS = ["Finding ID","Level","Status","Priority","Record IDs","Observation","Interface","Photo IDs","Surface IDs","Path IDs","Evidence","Problem","Mechanism","Alternative","Benefit","Trade-off","Verification","Confidence","Report Rows","Reason"]
LEVELS = ("architecture","component","feature")
DOMAINS = ("thermal","electrical","load","assembly")


# Finding Value Triage v2: uses the existing Reason column, no extra sheet
# and no speculative value scoring. These machine labels are intentionally
# independent from the report's presentation language.
FINDING_VALUE_AXES = ("性能","可靠性","成本","制造","架构","可迁移性","差异化")
FINDING_TRIAGE = ("入表","优先补证","保留观察")


def _finding_triage(reason):
    result = {}
    for key in ("价值维度","影响链","处置"):
        found = re.findall(r"(?:^|[；;\n])\s*"+re.escape(key)+r"\s*[:：]\s*([^；;\n]+)", reason)
        if len(found)!=1:
            return None, f"missing or repeated {key} in Reason"
        result[key]=found[0].strip()
    axes = [a.strip() for a in re.split(r"[,，、/]",result["价值维度"]) if a.strip()]
    if not axes or len(axes)!=len(set(axes)) or any(a not in FINDING_VALUE_AXES for a in axes):
        return None, "invalid engineering value axes"
    impact=result["影响链"]
    if len(impact)<10 or impact.lower() in ("unknown","none","n/a") or impact in ("未知","待确认","不清楚","需要验证"):
        return None, "Impact Chain must describe a concrete possible engineering effect"
    if result["处置"] not in FINDING_TRIAGE:
        return None, "invalid triage action"
    return {"axes":axes,"impact":impact,"action":result["处置"]}, ""


def _skill_commit():
    """Git HEAD of the checkout that holds this script; None for non-git (ZIP) installs."""
    import subprocess
    try:
        out = subprocess.run(["git","-C",str(Path(__file__).resolve().parent),"rev-parse","HEAD"],
                             capture_output=True,text=True,timeout=10)
    except (OSError,subprocess.SubprocessError):
        return None
    sha = out.stdout.strip().lower()
    return sha if out.returncode==0 and re.fullmatch("[a-f0-9]{40}",sha) else None


# One overview page holds 12 thumbnails; the same free-text Reason on more rows than that
# means a template was pasted instead of a per-photo observation.
OVERVIEW_PAGE_SIZE = 12


def _csv_write(path, fields, rows):
    f = io.StringIO(newline="")
    w = csv.DictWriter(f, fieldnames=fields)
    w.writeheader()
    w.writerows(rows)
    vision_review.atomic(path, f.getvalue().encode("utf-8-sig"))


def _csv_read(path, fields):
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not set(fields).issubset(reader.fieldnames or []):
            raise ValueError(f"{path.name}: missing required columns")
        return [{k:(r.get(k) or "").strip() for k in fields} for r in reader]


def _ids(s):
    return [v.strip() for v in re.split(r"[,;，；]", s) if v.strip()]


def _digest(p):
    with p.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest() if hasattr(hashlib,"file_digest") else _digest_chunks(f)


def _digest_chunks(f):
    h = hashlib.sha256()
    for block in iter(lambda:f.read(1024*1024), b""):
        h.update(block)
    return h.hexdigest()


def _photo_files(root):
    root = root.resolve()
    if not root.is_dir():
        raise ValueError("photo root must be a directory")
    paths = []
    for p in root.rglob("*"):
        if p.is_file() and p.suffix.lower() in PHOTO_SUFFIXES:
            if p.is_symlink() or not p.resolve().is_relative_to(root):
                raise ValueError("photo symlink or path outside approved local root")
            paths.append(p)
    return sorted(paths, key=lambda p:p.relative_to(root).as_posix())


def _box(text, width, height):
    xy = tuple(int(x.strip()) for x in text.split(","))
    if len(xy)!=4 or not (0<=xy[0]<xy[2]<=width and 0<=xy[1]<xy[3]<=height):
        raise ValueError("invalid native pixel crop")
    return xy


def cmd_index(args):
    out = Path(args.out_dir).resolve()
    root = Path(args.photos).resolve() if args.photos else None
    if root and (out == root or out.is_relative_to(root)):
        _die("discovery directory must be outside photo root (avoid indexing generated images)")
    if out.exists() and any(out.iterdir()):
        _die("discovery directory must be empty; do not overwrite review records")
    if args.no_photo and not args.reason.strip():
        _die("explicit no-photo reason required")
    paths = _photo_files(root) if root else []
    if root and not paths:
        _die("no supported photos; check input root, permissions and format before continuing")
    if root:
        other = [str(p.relative_to(root)) for p in root.rglob("*")
                 if p.is_file() and p.suffix.lower() in {".heic",".heif",".avif",".raw",".dng",".gif",".jxl"}]
        if other:
            _die("Unsupported photo formats; convert locally before indexing: " + ", ".join(other[:10]))
    out.mkdir(parents=True, exist_ok=True)
    rows = []
    # Paginated overview sheets; no resizing of original evidence or semantic inference.
    if paths:
        from PIL import Image, ImageDraw
    for start in range(0,len(paths),12):
        canvas = Image.new("RGB",(960,920),"white")
        draw = ImageDraw.Draw(canvas)
        for i,p in enumerate(paths[start:start+12]):
            rid = f"P{start+i+1:04d}"
            x,y = (i%3)*320,(i//3)*230
            width=height=""
            status,reason="pending",""
            try:
                with Image.open(p) as im:
                    preview = im.convert("RGB")
                    width,height = im.size
                    preview.thumbnail((300,195))
                    canvas.paste(preview,(x+(320-preview.width)//2,y+5))
            except (OSError,ValueError,Image.DecompressionBombError):
                status,reason="unreadable","Original image could not be decoded; obtain a readable copy or disclose limitation"
                draw.text((x+8,y+50),"UNREADABLE",fill="black")
            draw.text((x+8,y+205),f"{rid}  {width} x {height}",fill="black")
            rows.append(dict(zip(PHOTO_FIELDS,[rid,p.relative_to(root).as_posix(),_digest(p),width,height,status,"","",reason])))
        canvas.save(out/f"overview-{start//12+1:03d}.jpg",quality=90)
    _csv_write(out/"photo-index.csv",PHOTO_FIELDS,rows)
    surfaces = []
    if args.no_photo:
        surfaces.append({"接口面":"全部接口面","面向对象":"无照片","Surface ID":"S001","判读结论":"缺图","备注":args.reason})
    else:
        for i,(cls,target) in enumerate(SURFACE_CLASSES,1):
            surfaces.append({"接口面":cls,"面向对象":target,"Surface ID":f"S{i:03d}","判读结论":"未查看"})
    _csv_write(out/"surface-ledger.csv",DISC_SURFACE_FIELDS,surfaces)
    _csv_write(out/"paths.csv",PATH_FIELDS,[{"Path ID":f"H{i:03d}","Domain":d,"Status":"pending"} for i,d in enumerate(DOMAINS,1)])
    _csv_write(out/"findings.csv",FINDING_FIELDS,[{"Finding ID":f"F{i:03d}","Level":d,"Status":"pending"} for i,d in enumerate(LEVELS,1)])
    if paths:
        vision_review.challenge(out)
    (out/"discovery.json").write_text(json.dumps({"run_id":secrets.token_hex(16),"schema":"finding-discovery/v1","no_photo":args.no_photo,"reason":args.reason,"product_id":args.product_id,"scope_id":args.scope_id,"skill_commit":_skill_commit()},ensure_ascii=False,indent=2),encoding="utf-8")
    print(f"Indexed {len(rows)} photos. Index only. Photos require vision_review.py next-batch and signed review before reporting.")
    return 0


def cmd_crop(args):
    from PIL import Image
    directory = Path(args.discovery)
    rows = _csv_read(directory/"photo-index.csv",PHOTO_FIELDS)
    row = next((r for r in rows if r["Photo ID"]==args.photo_id),None)
    if row is None:
        _die("unknown photo ID")
    root = Path(args.photo_root).resolve()
    p = (root/row["Path"]).resolve()
    if not p.is_relative_to(root) or _digest(p)!=row["SHA256"]:
        _die("photo path/hash mismatch; original evidence changed")
    with Image.open(p) as im:
        xy = _box(args.box,*im.size)
        target = directory/"crops"/(args.photo_id+"-"+"-".join(map(str,xy))+".png")
        target.parent.mkdir(exist_ok=True)
        im.crop(xy).save(target)
    print(target)
    return 0


def _validate_ledgers(directory, photo_root=None, report_rows=None, identity=None):
    """Process/traceability checks only; never infer physical truth from checked boxes."""
    directory = Path(directory)
    issues, limitations = [], []
    stats = {}
    try:
        meta = json.loads((directory/"discovery.json").read_text(encoding="utf-8"))
        if meta.get("schema")!="finding-discovery/v1" or not isinstance(meta.get("no_photo"),bool):
            raise ValueError("invalid discovery schema")
        if "skill_commit" not in meta:
            issues.append("discovery.json has no skill_commit; re-run is not required but the Skill version that produced this ledger cannot be shown")
        elif meta["skill_commit"] is None:
            limitations.append("Skill commit not recorded (non-git install)")
        elif not re.fullmatch("[a-f0-9]{40}",str(meta["skill_commit"])):
            issues.append("discovery.json skill_commit is not a 40-hex Git SHA")
        photos = _csv_read(directory/"photo-index.csv",PHOTO_FIELDS)
        surfaces = _csv_read(directory/"surface-ledger.csv",DISC_SURFACE_FIELDS)
        paths = _csv_read(directory/"paths.csv",PATH_FIELDS)
        findings = _csv_read(directory/"findings.csv",FINDING_FIELDS)
        if identity is not None:
            for k in ("product_id","scope_id"):
                if meta.get(k) and identity.get(k)!=meta[k]:
                    issues.append(f"Discovery/workbook {k} mismatch or missing")
                elif not meta.get(k):
                    limitations.append(f"Discovery {k} not verified")
        def unique(rows,key,pattern):
            out={}
            for r in rows:
                rid=r[key]
                if not re.fullmatch(pattern,rid) or rid in out:
                    issues.append(f"Invalid or duplicate {key}: {rid}")
                else:
                    out[rid]=r
            return out
        pmap=unique(photos,"Photo ID",r"P\d{4,}")
        smap=unique(surfaces,"Surface ID",r"S\d{3,}")
        hmap=unique(paths,"Path ID",r"H\d{3,}")
        fmap=unique(findings,"Finding ID",r"F\d{3,}")
        no_photo=meta["no_photo"]
        root=Path(photo_root).resolve() if photo_root else None
        if no_photo:
            if photos or root or not str(meta.get("reason") or "").strip():
                issues.append("No-photo mode requires explicit reason, zero photos and no photo root")
            limitations.append("No photo evidence")
        elif not root:
            issues.append("Provide original --photo-root")
        else:
            actual={p.relative_to(root).as_posix():p for p in _photo_files(root)}
            listed=[r["Path"] for r in photos]
            if not actual or len(listed)!=len(set(listed)) or set(listed)!=set(actual):
                issues.append("Photo inventory incomplete, duplicate or changed; all originals must be indexed")
            for r in photos:
                p=actual.get(r["Path"])
                if p is None:
                    continue
                from PIL import Image
                if _digest(p)!=r["SHA256"]:
                    issues.append(f"{r['Photo ID']}: original hash changed")
                try:
                    with Image.open(p) as im:
                        im.load()
                        if (str(im.width),str(im.height))!=(r["Width"],r["Height"]):
                            issues.append(f"{r['Photo ID']}: original dimensions changed")
                except (OSError,ValueError,Image.DecompressionBombError):
                    if r["Status"]!="unreadable":
                        issues.append(f"{r['Photo ID']}: original image unreadable")
        detail=set()
        pending_detail=[]
        for r in photos:
            pid=r["Photo ID"]; status=r["Status"]
            if "DETAIL-PENDING" in r["Reason"].upper():
                pending_detail.append(pid)
                issues.append(f"{pid}: unresolved DETAIL-PENDING original-photo review; cannot finalize discovery")
            if status not in ("overview-reviewed","detail-reviewed","excluded","unreadable"):
                issues.append(f"{pid}: photo not triaged")
            elif status in ("overview-reviewed","detail-reviewed"):
                if not r["Record IDs"] or not r["View"]:
                    issues.append(f"{pid}: missing part/assembly group or view")
                if status=="detail-reviewed":detail.add(pid)
            else:
                if not r["Reason"]:issues.append(f"{pid}: exclusion/unreadable reason required")
                limitations.append(f"{pid}: {status}")
        templated = {}
        for r in photos:
            if r["Status"]=="overview-reviewed" and r["Reason"]:
                templated.setdefault(re.sub(r"\d+","#",r["Reason"].lower()),[]).append(r["Photo ID"])
        for text,ids in templated.items():
            if len(ids)>OVERVIEW_PAGE_SIZE:
                issues.append(f"{len(ids)} overview-reviewed photos share one templated Reason ({ids[0]}..{ids[-1]}); write a per-photo observation")
        def refs(text, mapping, label, require_detail=False):
            ids=_ids(text)
            for k in ids:
                if k not in mapping or (require_detail and k not in detail):
                    issues.append(f"{label}: unresolved or not detail-reviewed reference {k}")
            return ids
        required_classes={c for c,_ in SURFACE_CLASSES}
        if no_photo:
            if len(surfaces)!=1 or surfaces[0]["判读结论"]!="缺图" or surfaces[0]["接口面"]!="全部接口面":
                issues.append("No-photo mode requires the single missing-photo surface row")
        elif {r["接口面"] for r in surfaces}!=required_classes:
            issues.append("All interface classes must be addressed (additional instances share class); no silent omission")
        positive=set()
        for r in surfaces:
            sid=r["Surface ID"]; v=r["判读结论"]
            if v in ("缺图","不适用"):
                if not r["备注"]:issues.append(f"{sid}: missing reason for {v}")
                if v=="缺图":limitations.append(f"{sid}: missing view")
                continue
            if v not in ("有特征","无特征","无法判定"):
                issues.append(f"{sid}: interface not reviewed")
                continue
            pid=r["Photo ID"]
            if pid not in detail or not r["Record IDs"] or not r["面向对象"]:
                issues.append(f"{sid}: detail-reviewed photo, object and interface required")
            else:
                p=pmap[pid]
                try:
                    bx=_box(r["裁切框_原生像素"],int(p["Width"]),int(p["Height"]))
                    if v in ("有特征","无法判定") and bx==(0,0,int(p["Width"]),int(p["Height"])):
                        issues.append(f"{sid}: full-frame crop cannot localize a {v} surface; crop the region at native resolution")
                except (ValueError,TypeError):
                    issues.append(f"{sid}: invalid native crop")
                if r["照片文件"] and r["照片文件"]!=p["Path"]:
                    issues.append(f"{sid}: photo path does not match Photo ID")
            if v=="有特征":
                positive.add(sid)
                if not all(r[k] for k in ("特征形态","功能假设","区分依据_缺什么")):
                    issues.append(f"{sid}: feature requires shape, candidate function and discrimination evidence")
            if v=="无法判定":
                if not r["备注"]:issues.append(f"{sid}: ambiguity reason required")
                limitations.append(f"{sid}: ambiguous surface")
        if set(r["Domain"] for r in paths)!=set(DOMAINS):
            issues.append("All four path domains must be addressed")
        for r in paths:
            hid=r["Path ID"]; st=r["Status"]
            if st not in ("observed","candidate","unknown","not-applicable"):
                issues.append(f"{hid}: missing path assessment")
            if st=="not-applicable":
                if not r["Missing or validation"]:issues.append(f"{hid}: not-applicable reason required")
                continue
            refs(r["Photo IDs"],pmap,hid,True)
            if not all(r[k] for k in ("Nodes and interfaces","Evidence","Alternative","Missing or validation")):
                issues.append(f"{hid}: path nodes/interfaces, evidence, alternatives and validation required")
            if st in ("candidate","unknown"):limitations.append(f"{hid}: {st}")
        if {r["Level"] for r in findings}!=set(LEVELS):
            issues.append("All three discovery levels must be assessed")
        mapped_surfaces=set()
        linked=0
        value_counts={k:0 for k in FINDING_VALUE_AXES}
        triage_counts={k:0 for k in FINDING_TRIAGE}
        high_pending=[]
        candidates=0
        high_total=0
        for r in findings:
            fid=r["Finding ID"]; st=r["Status"]
            if st not in ("finding","candidate","no-finding","not-applicable"):
                issues.append(f"{fid}: discovery assessment incomplete")
                continue
            pids=refs(r["Photo IDs"],pmap,fid,True)
            sids=refs(r["Surface IDs"],smap,fid)
            hids=refs(r["Path IDs"],hmap,fid)
            mapped_surfaces.update(sids)
            if st in ("no-finding","not-applicable"):
                if not r["Reason"] or (st=="no-finding" and not r["Evidence"]):
                    issues.append(f"{fid}: explain negative assessment with evidence")
                continue
            if r["Priority"] not in ("high","normal") or r["Confidence"] not in ("high","medium","low"):
                issues.append(f"{fid}: explicit priority/confidence required")
            triage, triage_problem = _finding_triage(r["Reason"])
            if triage_problem:
                issues.append(f"{fid}: {triage_problem}")
            else:
                action=triage["action"]
                triage_counts[action]+=1
                for axis in triage["axes"]:value_counts[axis]+=1
                if r["Priority"]=="high" and action=="保留观察":
                    issues.append(f"{fid}: high priority cannot be deferred as mere observation")
                targets=_ids(r["Report Rows"])
                if action=="入表" and not targets:
                    issues.append(f"{fid}: triage=入表 requires mapped report row")
                if action in ("优先补证","保留观察") and targets:
                    issues.append(f"{fid}: triage={action} cannot claim formal report row")
                if action=="保留观察" and r["Priority"]!="normal":
                    issues.append(f"{fid}: retain-only requires normal priority")
                if action=="优先补证":
                    limitations.append(f"{fid}: unresolved high-impact or unclear engineering hypothesis")
                    if r["Priority"]=="high":high_pending.append(fid)
            if r["Priority"]=="high":high_total+=1
            if st=="candidate":candidates+=1
            fields=("Record IDs","Observation","Interface","Evidence","Problem","Mechanism","Alternative","Benefit","Trade-off","Verification")
            if not all(r[k] for k in fields):
                issues.append(f"{fid}: incomplete observation-to-mechanism chain")
            if r["Level"]=="architecture" and not hids:
                issues.append(f"{fid}: architecture finding must link a function path")
            if r["Level"]=="feature" and st=="finding":
                for sid in positive.intersection(sids):
                    if smap[sid]["Photo ID"] not in pids:
                        issues.append(f"{fid}: feature photo mismatch for {sid}")
            if r["Level"]=="feature" and not any(s in positive for s in sids):
                if st=="finding":
                    issues.append(f"{fid}: confirmed visual feature must link an observed surface")
                elif not r["Reason"]:
                    issues.append(f"{fid}: unresolved feature candidate requires explanation")
            if st=="candidate":limitations.append(f"{fid}: mechanism/feature candidate")
            if st=="finding" and r["Level"]=="feature" and no_photo:
                issues.append(f"{fid}: cannot assert an observed visual feature without photos")
            targets=_ids(r["Report Rows"])
            if targets and report_rows is not None:
                for target in targets:
                    if target not in report_rows or not re.search(r"(?<![A-Za-z0-9])"+re.escape(fid)+r"(?![A-Za-z0-9])",report_rows[target]):
                        issues.append(f"{fid}: report row {target} missing or not explicitly linked")
            if targets:linked+=1
        if report_rows is not None:
            for rid, text in report_rows.items():
                for fid in re.findall(r"(?<![A-Za-z0-9])F[0-9]{3,}(?![A-Za-z0-9])", text):
                    linked_row = fmap.get(fid)
                    if (not linked_row or linked_row["Status"] not in ("finding","candidate")
                            or rid not in _ids(linked_row["Report Rows"])):
                        issues.append(f"{rid}: unlinked or stale finding {fid}")
        for sid in sorted(positive-mapped_surfaces):
            issues.append(f"{sid}: observed feature not assessed in finding ledger")
        stats={"photos":len(photos),"detail_reviewed":len(detail),"pending_detail":len(pending_detail),
               "surfaces":len(surfaces),"paths":len(paths),"finding_records":len(findings),
               "candidate_records":candidates,"high_priority_records":high_total,
               "high_pending_count":len(high_pending),"high_pending_ids":high_pending,
               "triage_counts":triage_counts,"value_axis_counts":value_counts,
               "linked_findings":linked,"limitations":limitations}
    except (OSError,ValueError,TypeError,KeyError,ImportError) as exc:
        issues.append(f"Discovery input invalid: {exc}")
    return issues,stats


def validate_discovery(directory, photo_root=None, report_rows=None, identity=None):
    issues, stats = _validate_ledgers(directory, photo_root, report_rows, identity)
    try:
        d = Path(directory).resolve()
        meta = json.loads((d/"discovery.json").read_text(encoding="utf-8"))
        if not meta["no_photo"]:
            if not photo_root:
                raise ValueError("missing photo root")
            state, _ = vision_review.replay(d, Path(photo_root).resolve(), finalize=True)
            stats["vision"] = state
        else:
            stats["vision"] = {"status": "NO_PHOTO_LIMITED"}
    except (OSError, ValueError, KeyError, TypeError, ImportError) as exc:
        issues.append("Vision gate blocked: " + str(exc))
    return issues, stats


def cmd_discovery_check(args):
    issues,stats=validate_discovery(args.discovery,args.photo_root)
    print(json.dumps({"ok":not issues,"issues":issues,"stats":stats},ensure_ascii=False,indent=2))
    return 1 if issues else 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="表面特征发现台账（先于四表执行）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_index=sub.add_parser("index",help="Index all local photos and create discovery ledgers")
    source=p_index.add_mutually_exclusive_group(required=True)
    source.add_argument("--photos")
    source.add_argument("--no-photo",action="store_true")
    p_index.add_argument("--out-dir",required=True)
    p_index.add_argument("--reason",default="")
    p_index.add_argument("--product-id",default="")
    p_index.add_argument("--scope-id",default="")
    p_index.set_defaults(func=cmd_index)

    p_crop=sub.add_parser("crop",help="Extract a native-resolution evidence region")
    p_crop.add_argument("--discovery",required=True)
    p_crop.add_argument("--photo-root",required=True)
    p_crop.add_argument("--photo-id",required=True)
    p_crop.add_argument("--box",required=True)
    p_crop.set_defaults(func=cmd_crop)

    p_discovery=sub.add_parser("discovery-check",help="Validate complete discovery process before writing tables")
    p_discovery.add_argument("--discovery",required=True)
    p_discovery.add_argument("--photo-root")
    p_discovery.set_defaults(func=cmd_discovery_check)

    p_init = sub.add_parser("init", help="生成空白台账")
    p_init.add_argument("--out", default="surface-ledger.csv")
    p_init.add_argument("--force", action="store_true")
    p_init.add_argument("--no-photo", action="store_true", help="无照片时只记录一条缺图与结论限制")
    p_init.set_defaults(func=cmd_init)

    p_probe = sub.add_parser("probe", help="单区域周期性定量咨询")
    p_probe.add_argument("--photo", required=True)
    p_probe.add_argument("--box", required=True, help="x0,y0,x1,y1 原生像素")
    p_probe.add_argument("--lag-min", type=int, default=10)
    p_probe.add_argument("--lag-max", type=int, default=240)
    p_probe.add_argument("--r-min", type=float, default=0.45, help="（保留）绝对相关系数下限")
    p_probe.add_argument("--ratio-min", type=float, default=1.6, help="环内峰/环均值 的显著性下限")
    p_probe.add_argument("--deblock", type=float, default=2.0, help="去 JPEG 块效应的高斯 sigma")
    p_probe.add_argument("--detrend", type=float, default=0.25, help="去照明梯度的背景低通 sigma（占裁切边长比例）")
    p_probe.set_defaults(func=cmd_probe)

    p_check = sub.add_parser("check", help="旧台账诊断，不能验收")
    p_check.add_argument("--ledger", default="surface-ledger.csv")
    p_check.set_defaults(func=cmd_check)

    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
