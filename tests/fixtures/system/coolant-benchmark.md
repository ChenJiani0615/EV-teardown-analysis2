## 0. 对象、证据范围与关键不确定项

Synthetic coolant; no actual vehicle or market evidence. Record ID=SYN-VALVE; cost input links coolant-prices.csv. No image supplied.

## A. 机械结构分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| M01 SYN-VALVE: A keyed actuator seat controls angular orientation〔推断：synthetic input; geometry not measured〕 | 明确独立定位件路线｜同功能同边界；直接可比仅针对定位机制，节拍/量产性能未知｜〔模型先验，未核验〕 | the key can prevent reversed installation before fastening; inference only | key stress and tool access need checking | 候选：A keyed actuator seat controls angular orientation. The hypothesis is that the key can prevent reversed installation before fastening; an alternative is that the feature only aids tooling. Target 目标：preserve insulation or orientation requirements; the tradeoff is key stress and tool access need checking. 验证：assemble both allowed and reversed orientations; reject a design that can latch in reverse. 判定：only transfer after the stated acceptance test passes; actual time and savings remain unknown. |

## B. 材料应用分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| MAT01 SYN-VALVE: material grade unknown〔推断：synthetic〕 | polymer versus metal locating feature｜不可比：牌号与温度条件未知，仅路线参考｜〔模型先验，未核验〕 | Function: locate; Objective: maintain position at low mass | Constraints: temperature/creep/insulation unknown; Free variables: section and material | 候选：screen resin only after target 目标 temperature and creep limits are known. 验证：measure aged deflection. 判定：reject any material exceeding the drawing tolerance; no unsupported ranking. |

## C. 成本构成分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| C01 SYN-VALVE: delivered M5 component; supplier process included〔推断：synthetic〕 | separate versus integrated locator｜条件可比：调整=ΔMAT+ΔVA+tooling per volume；假设=same tested function｜〔模型先验，未核验〕 | May remove one insertion action; no time evidence | Tooling, yield and service costs may rise | 候选 O-SYN-01 linked to SYN-VALVE; target 目标 is unchanged function. ΔMAT and ΔVA use the same Should-Cost model; no numerical saving entered without changed inputs. 验证：pilot yield and timed assembly. 判定：positive net cash effect at stated volume plus passed functional tests; capacity release reported separately. |

## D. 总装工艺流程表

| 步骤 | 对象／部件 | 工艺或操作 | 先决条件及顺序依据 | 关键控制点 | 潜在缺陷及检查方式 | 证据状态 |
|---|---|---|---|---|---|---|
| D01 | SYN-VALVE | Candidate: orient and seat component | 前置：无；候选路线，定位先于锁紧 | Handling/orientation/access; no assumed fastener count | Reverse seating → poka-yoke trial | 〔推断：synthetic〕 |
| D02 | SYN-VALVE | Candidate: secure and inspect | 前置：D01；候选路线 | Fastening method and rework access to validate | Misalignment → gauge check; no invented cycle time | 〔推断：synthetic〕 |

## 结论

主要来自模型先验，未经核验。All findings are candidates, not production claims. Numeric cost is only in the linked Should-Cost input.
