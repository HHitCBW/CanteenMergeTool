# CanteenMergeTool v1.3.9（食堂合并 + 通用 Excel / CSV 自动分类正式版）

> **Local-first · Rule-based · Privacy-conscious**  
> 完整保留并加固食堂采购清单自动归类与配送分析表无损合并能力，同时正式合流**通用规则驱动 Excel / CSV 自动分类引擎**与**纯应用内安全更新**——纯离线、免 API Key、不上传表格数据，无需改代码即可适配食堂、办公用品、仓库物料等多行业表格自动归类。

---

## v1.3.9 核心亮点

- **食堂合并（稳定核心）**：多日期工作表识别、跨年推断、表尾合计行安全插行与 `SUM` 范围自动扩展、样式与 `H:I` 合并续延；修复合法同日多笔相同采购被误判重复问题，并优化批量归类引擎复用性能。
- **通用规则驱动分类（正式合流）**：支持 `.xlsx` / `.xls` / 假 `.xls`（HTML 表格或改后缀 `.xlsx`）/ `.csv`；智能表头探测与文本特征列推荐（避免误选“序号”列）；同级关键词包含消歧（更具体词优先，保留完整溯源）；字符 2-gram 倒排缓存离线推荐；三表汇总 + 大小写安全按分类拆表导出，默认不静默覆盖旧导出。
- **纯应用内更新（不跳转浏览器）**：支持启动静默检测与手动检查、GitHub 官方源直连 + 国内加速镜像自动回退（具备官方 SHA-256 时启用）、应用内流式进度条下载、SHA-256 完整性校验与一键热替换重启。
- **零代码可视化场景规则编辑器**：内置食堂五大品类、办公用品、仓库物料 3 套预设场景，支持自由增删分类/关键词/排除词/优先级与 JSON 导入导出，改名/删场景自动联动清理词典。

---

## 本地运行、测试与打包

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

## 反馈与开源协议

- 欢迎在 [GitHub Issues](https://github.com/HHitCBW/CanteenMergeTool/issues) 提交问题反馈与新行业规则模板建议。
- 基于 [MIT License](./LICENSE) 开源。
