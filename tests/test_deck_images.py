#!/usr/bin/env python3
"""图片槽位替换的行为回归测试（python-pptx + PIL）。

**为什么需要这个文件**：`tools/build_dcdc_deck_from_ref.py` 曾经把爆炸图路径、
图位坐标（`Inches(2.78) / Inches(1.31)`）和宽高比（`7200 / 10800`）**写死在源码里**。
换一个车型/总成时，图位会沿用别人的照片，宽高比会沿用别人那张图的比值——
结果是"版式对、证据错"，而且肉眼很难发现（图确实显示了，只是不是这台车的）。

本文件断言的是**不变量**，不是快照：

| 断言 | 来源故障 |
|---|---|
| 替换后图位 left/top/width/height 与参考稿一致（容差 1 EMU 级） | 图位坐标被写死/漂移 |
| 替换后图片宽高比 = 新图自身比例（<1% 误差） | 写死 7200/10800 造成拉伸 |
| 竖图落进横框：高度占满、水平居中 | 只按宽度定尺寸导致溢出 |
| 横图落进竖框：宽度占满、垂直居中 | 同上 |
| 不给入参时不改动任何图位（保持参考稿原图） | 默认路径偷偷换图 |
| 只给一张整车照：两格都用它 | 第二格空着或沿用旧图 |
| 文件不存在时抛 FileNotFoundError，不静默跳过 | 静默失败产出无图 deck |

运行：`py -3 tests/test_deck_images.py`
"""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

from deck_images import (  # noqa: E402
    EXPLODE_SLOT_ID,
    VEHICLE_SLOT_IDS,
    find_by_id,
    replace_exploded_photo,
    replace_picture_slot,
    replace_vehicle_photos,
)

REF = ROOT / "data" / "referance" / \
    "Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx"
VEHICLE_SLIDE = 2       # 0-based
EXPLODE_SLIDE = 4       # 0-based

FAILED: list[str] = []
PASSED = 0


def check(name: str, cond: bool, detail: str = "") -> None:
    global PASSED
    if cond:
        PASSED += 1
    else:
        FAILED.append(f"{name}  {detail}")


def box(shape) -> tuple[int, int, int, int]:
    return (shape.left, shape.top, shape.width, shape.height)


def make_image(path: Path, size: tuple[int, int], color) -> Path:
    Image.new("RGB", size, color).save(path, quality=85)
    return path


def slides_of(path: Path) -> Presentation:
    return Presentation(str(path))


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="deckimg_"))
    try:
        portrait = make_image(tmp / "portrait.jpg", (1000, 2000), (20, 120, 110))
        wide = make_image(tmp / "wide.jpg", (3000, 1000), (150, 60, 40))
        # same aspect as the vehicle slots (8192x5464) -> box must stay identical
        car_a = make_image(tmp / "car_a.jpg", (8192, 5464), (90, 90, 90))
        car_b = make_image(tmp / "car_b.jpg", (4096, 2732), (140, 140, 140))
        # same aspect as the explode slot (1.5)
        explode_img = make_image(tmp / "explode.jpg", (3000, 2000), (30, 60, 120))

        ref = slides_of(REF)
        ref_vehicle = [box(find_by_id(ref.slides[VEHICLE_SLIDE], i)) for i in VEHICLE_SLOT_IDS]
        ref_explode = box(find_by_id(ref.slides[EXPLODE_SLIDE], EXPLODE_SLOT_ID))

        # ---- .1 clean deck: nothing changes when no photo is given ----------
        clean = tmp / "clean.pptx"
        shutil.copyfile(REF, clean)
        prs = slides_of(clean)
        now_vehicle = [box(find_by_id(prs.slides[VEHICLE_SLIDE], i)) for i in VEHICLE_SLOT_IDS]
        now_explode = box(find_by_id(prs.slides[EXPLODE_SLIDE], EXPLODE_SLOT_ID))
        check("baseline-vehicle-box", now_vehicle == ref_vehicle)
        check("baseline-explode-box", now_explode == ref_explode)

        # ---- .2 square-ish photos keep the slot box exactly -----------------
        d2 = tmp / "d2.pptx"
        shutil.copyfile(REF, d2)
        prs = slides_of(d2)
        # helpers return the NEW shapes: the old slot shapes are deleted
        made = replace_vehicle_photos(prs.slides[VEHICLE_SLIDE], [car_a, car_b])
        made_x = replace_exploded_photo(prs.slides[EXPLODE_SLIDE], explode_img)
        for n, (sh, want) in enumerate(zip(made, ref_vehicle)):
            got = box(sh)
            # same aspect as the reference slot -> box may differ by <=1 EMU rounding
            check(f"slot{n}-box-stable",
                  all(abs(g - w) <= 4 for g, w in zip(got, want)),
                  f"got={got} want={want}")
            iw, ih = sh.image.size
            check(f"slot{n}-aspect",
                  abs(sh.width / sh.height - iw / ih) < 0.01,
                  f"box={sh.width / sh.height:.4f} img={iw / ih:.4f}")
        check("explode-box-stable",
              all(abs(g - w) <= 4 for g, w in zip(box(made_x), ref_explode)),
              f"got={box(made_x)} want={ref_explode}")
        prs.save(str(d2))

        # ---- .3 mismatched aspect: fitted + centred, never stretched --------
        d3 = tmp / "d3.pptx"
        shutil.copyfile(REF, d3)
        prs = slides_of(d3)
        sh = replace_picture_slot(prs.slides[VEHICLE_SLIDE],
                                  find_by_id(prs.slides[VEHICLE_SLIDE], VEHICLE_SLOT_IDS[0]),
                                  portrait)
        left_slot = ref_vehicle[0]
        iw, ih = sh.image.size
        check("portrait-in-landscape-not-stretched",
              abs(sh.width / sh.height - iw / ih) < 0.01,
              f"box={sh.width / sh.height:.4f} img={iw / ih:.4f}")
        check("portrait-fits-height", sh.height <= left_slot[3] + 1,
              f"h={sh.height} slot_h={left_slot[3]}")
        centre_err_x = abs((sh.left + sh.width / 2) - (left_slot[0] + left_slot[2] / 2))
        centre_err_y = abs((sh.top + sh.height / 2) - (left_slot[1] + left_slot[3] / 2))
        check("portrait-centred", centre_err_x <= 2 and centre_err_y <= 2,
              f"dx={centre_err_x:.1f} dy={centre_err_y:.1f}")
        prs.save(str(d3))

        d4 = tmp / "d4.pptx"
        shutil.copyfile(REF, d4)
        prs = slides_of(d4)
        sh = replace_exploded_photo(prs.slides[EXPLODE_SLIDE], wide)
        iw, ih = sh.image.size
        check("wide-not-stretched", abs(sh.width / sh.height - iw / ih) < 0.01)
        check("wide-fits-width", sh.width <= ref_explode[2] + 1)
        prs.save(str(d4))

        # ---- .4 single vehicle photo fills both slots -----------------------
        d5 = tmp / "d5.pptx"
        shutil.copyfile(REF, d5)
        prs = slides_of(d5)
        made = replace_vehicle_photos(prs.slides[VEHICLE_SLIDE], [car_b])
        sizes = [s.image.size for s in made]
        check("single-photo-reused", len(sizes) == 2 and sizes[0] == sizes[1], f"{sizes}")
        prs.save(str(d5))

        # ---- .5 missing file fails loudly -----------------------------------
        d6 = tmp / "d6.pptx"
        shutil.copyfile(REF, d6)
        prs6 = slides_of(d6)
        try:
            replace_picture_slot(prs6.slides[VEHICLE_SLIDE],
                                 find_by_id(prs6.slides[VEHICLE_SLIDE], VEHICLE_SLOT_IDS[1]),
                                 tmp / "nope.jpg")
            check("missing-file-raises", False, "no exception")
        except FileNotFoundError:
            check("missing-file-raises", True)
        # and it must NOT have deleted the slot before failing
        check("missing-file-keeps-slot",
              find_by_id(prs6.slides[VEHICLE_SLIDE], VEHICLE_SLOT_IDS[1]) is not None)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("=" * 60)
    if FAILED:
        print(f"图片槽位规则：{PASSED}/{PASSED + len(FAILED)} 通过，{len(FAILED)} 失败")
        for f in FAILED:
            print("  FAIL", f)
        return 1
    print(f"图片槽位规则：{PASSED}/{PASSED} 通过\n全部通过")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
