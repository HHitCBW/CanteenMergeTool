# CanteenMergeTool v1.3.8-beta（通用 Excel 自动分类探索版）

> **Local-first · Rule-based · Privacy-conscious**  
> 在完整保留并加固原食堂采购清单合并能力（`v1.3.8-stable`）的基础上，抽离独立的**规则驱动通用 Excel 自动分类引擎**——纯离线、免 API Key、不上传表格数据，无需修改代码即可适配办公用品、仓库物料、商品清单等跨行业表格自动归类。

---

## Stable 与 Beta 版本区别

| 特性 | `v1.3.8-stable` | `v1.3.8-beta`（本版本） |
| :--- | :---: | :---: |
| 食堂采购清单归类与配送分析表无损合并 | ✅ 稳定保留 + 全部 P0 加固 | ✅ 100% 完整保留 |
| 重复合并防呆、表尾合计行插入与 SUM 扩展 | ✅ | ✅ |
| 通用规则引擎（优先级、排除词、同级冲突检测、离线模糊推荐） | — | ✅ |
| 零代码可视化场景规则编辑器（内置办公/仓库/食堂 + 自定义） | — | ✅ |
| 任意 `.xls`/`.xlsx` 表头自动探测 + 三表/分表导出 | — | ✅ |
| 100% 纯离线、无 AI API 依赖 | ✅ | ✅ |

---

## 通用模式 3 步快速体验

1. 启动应用后在顶栏切换至 **「通用分类 Beta」**；
2. 拖入 [`examples/office/input_sample.xlsx`](./examples/office/input_sample.xlsx)（或 [`examples/warehouse/input_sample.xlsx`](./examples/warehouse/input_sample.xlsx)），程序自动探测工作表、表头行与商品名称列；
3. 选择对应场景（如「办公用品采购分类」），点击 **「运行预览」** 查看每条命中的规则、同级冲突与离线推荐，可现场修正并一键记住到词典，最后点击 **「导出结果 Excel」**（支持输出三表汇总 + 可选按分类拆分独立工作表）。

---

## 本地运行、测试与打包

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe selftest.py
.\.venv\Scripts\python.exe app.py
```

打包单文件 Windows Beta EXE：
```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean CanteenMergeTool.spec
```

---

## 反馈与开源协议

- 欢迎在 [GitHub Issues](https://github.com/HHitCBW/CanteenMergeTool/issues) 提交 Beta 测试反馈、误分类案例与新场景模板建议。
- 基于 [MIT License](./LICENSE) 开源。
