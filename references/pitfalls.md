# coursework · 已知边界与踩坑大全

本表汇总已实测复现的 Word/LibreOffice/python-docx/门禁坑点，排查异常或改脚本前必查。

## 1. Office / LibreOffice / PowerShell 硬坑

- **Word COM 写新文件必挂死**：`SaveAs`/`SaveAs2`/`ExportAsFixedFormat`/`PrintOut` 在 Windows+Word 下会 300s 无响应；仅就地 `Save()` 正常。**docx→pdf 与 `.doc→.docx` 一律走 LibreOffice headless + 独立 `-env:UserInstallation` profile**。
- **soffice stderr 无害噪声**：`"Could not find platform independent libraries <prefix>"` 与成败无关；成败**只看两项**：① 退出码 = 0；② 目标文件落盘且大小 > 0。
- **PowerShell 调 soffice**：禁用 `Start-Process -Wait`（挂死时超时失效）；须先缓存 `$proc.Handle`、轮询超时强杀（含 `soffice.bin` 子进程），结束后 `WaitForExit()` 再读 `ExitCode`。
- **模板未必是 `.doc`**：第 0 步统一跑 `doc_to_docx.py`，脚本自动分流 `.doc` 转档与 `.docx` 直通改名。
- **验证先复制副本**：严禁在用户原件上试写。

## 2. python-docx 与模板几何坑（B1–B20）

- **下标漂移（B1–B3）**：插/删段落后数字下标全漂 → 先抓 `para._p` 元素引用，同名段用 `collect_named()` 一次收齐；`add_paragraph()` 挂文末，必须 `anchor._p.addnext(p._p)`。
- **`doc.paragraphs` 身份比较失效**：每次返回新对象，`list.index()` 必失败 → 用文本匹配。
- **表格键值方向**：字典映射是 `{标签: 值}`，切勿写反。
- **代码段/红色占位继承**：模板代码段若带红色或首行缩进 2 字符，填入时须去红转黑、去首行缩进、左对齐；代码行按等宽字体排除断句误报；docstring 内勿嵌三引号。
- **段落数两套口径**：Word 含单元格、python-docx body 不含 → 跨格式比对用非空正文段落数 + 表格总字符数。
- **B10（禁抄历史数值）**：图宽/题注格式必须现场从当前模板推导，绝不把上次结果当定则。
- **B11（`截图N` 是坑不是规范）**：红色占位符一律替换为规范题注，绝不模仿。
- **B12（填表丢格式拆封面）**：只改 run 会回落 Normal `SpaceAfter=8pt` 撑破封面 → 必走 `snapshot_para_format` / `restore_para_format`。
- **B13（分页机制因模板而异）**：不同模板有的用分节符、有的用空段落撑高 → 模板用什么就用什么。
- **B14（正文替换勿越封面边界）**：走 `fill_code_blocks()` 内置封面保护。
- **媒体复用与 drawing 读取**：校徽多次引用有多个 rid 但指向同一 media → 按 media 文件名统计；`inline_shapes` 不含 `wp:anchor` → 统一从段落 drawing 读（`_drawing_entries`）；装饰图判定只保留一处实现。
- **B15（门禁基线先跑原模板）**：若原模板自身就触发某 FAIL（如封面横幅被判内容图、空日期槽高度、补实验必然多节），先区分“模板固有”与“我引入的”。补实验类文档分节判据应为“每节页面设置对齐模板某节 + 节数 ≥ 模板”。
- **B16（`.doc→.docx` 几何漂移）**：转档可能撑大空段字号、钉死封面表宽、吃掉 `sectPr` 前空段 → 转档后跑 `restore_converted_geometry` + Word 只读几何校验。
- **B17（日期勿填进 `sectPr` 载体段）**：日期槽必须是 `sectPr` 载体之前那段空段，定位须显式排除承载 `sectPr` 的段落。
- **B18（run 不继承段落标记 rPr）**：填值须保留原 run 的 `rPr` 或拷贝 `w:pPr/w:rPr` 给新 run。
- **B19（空段高度）**：`_para_height` 取值顺序须为 `run → 段落标记 → 段落样式 → 10.5pt`。
- **B20（Word 与 LibreOffice 右边距换行差异）**：封面表首列若在 LibreOffice 折行导致 PDF 跨页，显式把表右内边距置 0（保留左内边距）。

## 3. 流程与隐私门禁坑

- **缺环境三方案 & 满意才删**：不擅自装、不装完秒删（避免要改时重装）；登记 `.cleanup_pending.json` 跨会话可续。
- **环境两层叠加**：作业要求指定优先，未指定才用本机补；提交物零模拟/AI 痕迹，诚实只写汇报。
- **时间轴 & 出图适配**：开工前问一次开始+截止时间；出图前先判适配性（不适合 `pixel-shot` 的换生图/SVG/不配图；生图模型额度不足/402 不重试）。
- **公开仓 PII 防线**：本仓启用 `.githooks/pre-commit`（`git config core.hooksPath .githooks`）自动跑 `tests/check_no_pii.py`，红灯严禁提交；若不慎外泄须立即重写远端历史并 `gc` 复查。
