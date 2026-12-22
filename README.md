# 食堂配送分析合并工具（CanteenMergeTool v1.3.6）

> 面向食堂与餐饮后勤的采购清单自动归类与配送分析表合并工具（MIT 开源）—— **纯离线现代 WebUI 桌面应用**，支持 `.xls` / `.xlsx` 采购清单按五大品类自动归类并入配送分析表，原样保留表格样式、公式、列众数字号与合并单元格。

---

## 核心特性

- **现代离线桌面交互（StudyWhale 同源设计系统）**：
  - 内置 **8 套大厂与经典主题 × 浅/深双模式**（克劳德暖纸 Claude、Linear 极光、Vercel 极简、鲸鱼蓝、青竹、暖橘、紫藤、石墨），自动持久化保存；
  - 底部悬浮毛玻璃胶囊四栏导航：**`工作台` · `仪表盘` · `分类词典` · `皮肤`**；
  - 支持**点击浏览**或**直接拖拽 Excel 文件**放入对应槽位，合并完成一键打开生成表格或定位所在文件夹。
- **精准无损 Excel 合并内核（`merge_core.py`）**：
  - 自动读取按日期分工作表（如 `11月2日`）的 `.xls` / `.xlsx` 采购清单；
  - 自动按历史记录与规则库归类至五大品类（`蔬菜类` / `肉类` / `米面粮油调料类` / `易耗品类` / `水果酸奶酒水`）；
  - 严格延续原表序号、字体字号、边框底色、金额公式（`=E{r}*F{r}`）、日期补零格式与 `H:I` 合并单元格，且**绝不改动原文件**（在同目录生成 `*_已合并.xlsx`）。
- **新品名快速归类 + 永久分类词典**：
  - 遇到无法自动识别的新品名时弹出胶囊单选框，勾选「记住分类」即自动写入本机分类词典，后续合并自动识别，也可在「分类词典」页随时增删改。
- **分析仪表盘**：
  - 自动汇总累计合并次数、累计整理条目、累计核算金额与最近一次合并的五大品类分布柱状图。

---

## 本地运行与打包

### 1. 创建虚拟环境并运行
```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe selftest.py
.\.venv\Scripts\python.exe app.py
```

### 2. 打包为单文件 Windows EXE
```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean CanteenMergeTool.spec
```
产物将输出至 `dist\食堂配送分析合并工具.exe`（基于 Windows 内置 Edge WebView2 运行时，无需额外安装浏览器）。

---

## 问题反馈与开源协议

- 遇到 BUG 或有新功能建议，欢迎在 [GitHub Issues](https://github.com/HHitCBW/CanteenMergeTool/issues) 提交反馈。
- 本项目基于 [MIT License](./LICENSE) 开源。
