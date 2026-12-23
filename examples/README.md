# 脱敏示例文件说明（Examples）

本目录提供**完全脱敏**的输入 / 输出 Excel 示例，便于在不安装软件、不准备真实业务数据的情况下，直观了解 `CanteenMergeTool` 的用途与输出效果。

> **能力边界说明**
> - `canteen/` 为 **`v1.3.8-stable` 已落地并真实运行的食堂采购归类合并示例**（输出文件由程序核心引擎直接生成）。
> - `office/` 与 `warehouse/` 为 **`v1.3.8-beta` 通用规则驱动 Excel 自动分类的目标格式与验证示例**（展示跨行业可配置分类、冲突检测与未匹配追踪能力）。

## 示例索引

| 目录 | 适用版本 | 场景说明 | 包含文件 |
| :--- | :--- | :--- | :--- |
| [canteen/](./canteen/) | Stable & Beta | 食堂多日采购清单 → 五大品类配送分析表无损追加合并 | `01_采购清单_示例输入.xlsx`、`02_配送分析表_合并前模板.xlsx`、`03_配送分析表_合并后示例输出.xlsx` |
| [office/](./office/) | Beta（通用模式） | 办公用品采购清单自动分类（含规则冲突与未匹配追踪） | `input_sample.xlsx`、`output_sample.xlsx` |
| [warehouse/](./warehouse/) | Beta（通用模式） | 仓库物料入库清单自动分类（含规则冲突与未匹配追踪） | `input_sample.xlsx`、`output_sample.xlsx` |

## 一键重新生成示例

```powershell
python examples/generate_examples.py
```
