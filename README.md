# 食堂配送分析合并工具（CanteenMergeTool v1.3.6）

> 面向食堂与餐饮后勤的采购清单自动归类与配送分析表合并工具（MIT 开源）—— **纯离线现代 WebUI 桌面应用**，支持 `.xls` / `.xlsx` 采购清单按五大品类自动归类并入配送分析表，原样保留表格样式、公式、列众数字号与合并单元格。

---

## 核心特性

- **现代离线桌面交互**：
  - 内置 **8 套现代与经典主题 × 浅/深双模式**（克劳德暖纸、Linear 极光、Vercel 极简、深海蓝、青竹、暖橘、紫藤、石墨），自动持久化保存；
  - 底部悬浮毛玻璃胶囊四栏导航（`工作台` · `仪表盘` · `分类词典` · `皮肤`）与主题联动极简滚动条；
  - 支持**点击浏览**或**直接拖拽 Excel 文件**放入对应槽位，合并完成一键打开生成表格或定位所在文件夹。
- **分层解耦架构**：
  - **`core/`**：独立拆分 `rules.py`（分类规则）、`reader.py`（源表读取与 `.xls` 转换，自动沿用目标表年份）、`writer.py`（无损写入与统计）；
  - **`storage.py`**：独立的本地状态、自定义分类词典与历史记录持久化层；
  - **`app.py`**：轻薄的 PyWebView 桌面外壳与 JS Bridge；
  - **`assets/`**：结构（`index.html`）、样式（`styles.css`）、色板数据（`themes.js`）与交互逻辑（`app.js`）四层分离。
- **新品名快速归类 + 永久分类词典**：遇无法自动识别的新品名弹出胶囊单选框，勾选「记住分类」自动写入本机词典。
- **分析仪表盘**：自动汇总累计合并次数、累计整理条目、累计核算金额与五大品类分布柱状图。

---

## 本地运行与打包

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe selftest.py
.\.venv\Scripts\python.exe app.py
```

打包单文件 Windows EXE：
```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean CanteenMergeTool.spec
```

---

## 问题反馈与开源协议

- 遇到 BUG 或有功能建议，欢迎在 [GitHub Issues](https://github.com/HHitCBW/CanteenMergeTool/issues) 提交反馈。
- 本项目基于 [MIT License](./LICENSE) 开源。
