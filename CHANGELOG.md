# 更新记录

## 3.0.4 — 2026-12-13

### 修复：转档会改坏封面几何，而保真闸门只比数量 ⇒ 漂移一路溜到交付物

做《算法设计与分析》四实验报告时，交付物封面被劈成两页（日期独占第 2 页、
实验一被顺带挤到第 3 页）。根因**不在填表**，而在 `.doc → .docx` 转档改坏了封面节的格式 ——
而 `doc_to_docx.py` 的保真闸门只比**数量**（表/图/节/段/字符），数量全等也照样漏。

Word COM 只读实测的三处损伤：

1. **空段字号被撑大** —— 原件该段**无显式字号**（继承 Normal 10.5pt），转档写成
   `<w:sz w:val="120"/>`（60pt）⇒ 其下内容整体下移 63pt。
2. **封面表 `tblPr` 被钉死** —— 原件 `tblW=auto` → 转档 `tblW=6748 dxa` + `jc` + `tblCellMar`
   ⇒ 首列被钉死 80pt，「课程名称：」换行 ⇒ 首行 32.25pt 变 63pt。
3. **紧邻承载 sectPr 的段之前的那段空段被吃掉** —— 模板预留的 22pt 日期行没了
   ⇒ 日期只能写进分节符载体 ⇒ 封面被撑破。

修法（**还原，不是重新设计**；真值 = 老师原 `.doc`）：

- `docx_fill.restore_converted_geometry()` —— 按原件逐段/逐表对齐还原：
  空段显式字号、表 `tblPr` + 每格 `tcW` 逐字还原、补回被吃掉的空段
  （`--restore-scope cover|all`，默认只补封面节 —— 补正文节会改变分页）。
- `docx_fill.geometry_report()` —— **几何闸门**（Word 只读）：逐节段数 / 空段字号 /
  表列宽与各行 y / 节首末段页码 / 总页数；封面节段数不等即 FAIL，其余节 WARN。
- `doc_to_docx.py` —— `.doc` 路线转档后自动还原并跑几何闸门；新增 `--no-restore` / `--restore-scope`。

### 修复：另外三处「调用写了 ≠ 效果达成」

- **`_para_height` 对空段回退 10.5pt** —— 空段高度由**段落标记**的 `w:sz` 决定。
  旧实现只读 `p.runs[0].font.size` ⇒ 模板预留的 22pt 日期槽被估成 12.6pt，
  填上日期后变 26.4pt ⇒ 同一行相对差 13.8pt ⇒ 门禁误报「封面溢出」
  （而 Word 只读实测封面完全没变高）。⇒ 新增 `_para_font_size_pt()`：run → 段落标记 → 样式 → 10.5。
- **`find_cover_blocks` 的日期槽指向错了段** —— 原来取「承载 sectPr 的段」本身，
  即使转档修好也会复发。⇒ 改为「载体**之前**那段空段」。
- **`check_docx.py` 缺页级断言** —— 纯高度比较看不出跨页（上一轮就是靠高度差判 PASS，
  而封面实际已被劈开）。⇒ 新增 `check_cover_single_page()`：Word 只读量页码，
  封面段落 + 封面表必须落在同一页；Word COM 不可用时**跳过并标 WARN**（不静默算 PASS）。

### 新增：LibreOffice 兼容垫片（PDF 侧封面不跨页）

Word 允许**标点溢出右边界**，LibreOffice 不允许：首列 80pt、左右内边距各 5.4pt
⇒ 可用 69.2pt，而「课程名称：」@14pt 要 70pt ⇒ Word 压成单行，LibreOffice 换行
⇒ **PDF 封面被劈成两页**（模板自己的 PDF 也这样：8 页 vs Word 7 页）。

⇒ 还原时若表是固定布局且有单元格「差一点放不下」，把表的**右**内边距显式写成 0
（**左内边距保留** ⇒ 文字位置不动）。变体实测：Word 几何**逐项不变**
（列宽 80/257.4、各行 y 422/453.5/…、总页数 7），PDF 回到 7 页、封面完整一页。

### 同步位置

- `scripts/docx_fill.py`、`scripts/doc_to_docx.py`、`scripts/check_docx.py`、
  `SKILL.md` §7 已知边界表（B16–B20）、`README.md` 已知边界段。

## 3.0.3 — 2026-12-11

### 修复：门禁三处判定缺陷（补实验类交付物必踩）

本次做《算法设计与分析》四实验报告时，`check_docx.py` 对**原始模板自己**就报 4 项 FAIL ——
说明是判定逻辑的缺陷，不是成品的问题。三处根因与修法：

1. **封面横幅被误判成内容图**（`docx_fill._drawing_entries`）
   - 旧判据只有一条「同一 media 被引用 ≥3 次且尺寸一致」——那只对「每个实验封面各放一个校徽」的模板成立。
     本模板的封面校名照片**全文只出现一次** ⇒ 被当成内容图 ⇒ 门禁要求它配题注 + 与内容图同宽。
   - 修法：新增判据 —— **封面表之前的图 = 封面横幅 = 装饰图**（`_banner_para_cut`）。
2. **封面预留的空日期槽被漏算**（`docx_fill.find_cover_blocks`）
   - 旧逻辑只按日期**文本**找日期段；模板封面在「学院」下面预留了一行**空的**日期位（承载封面节 sectPr 的那段）。
     模板侧封面高度被低估一行，学生把日期填进去后成品多出这一行 ⇒ 相对比较必然超容差 ⇒ 误报「封面会溢出」。
   - 修法：学院段之后、封面节结束之前若全是空段，则该段区即预留日期槽，计入封面高度。
3. **分节符只比节数**（`check_docx.check_sections_consistent`）
   - 旧判据是「成品节数 == 模板节数」。但模板节数 =「模板里有几个实验就有几节」+ 1 节封面，
     老师要求「把缺的实验补上、四个实验放一个文档」⇒ **必然**比模板多节 ⇒ 任何补实验的交付物都被判 FAIL。
   - 修法：改成判实质 —— ① 成品节数 ≥ 模板节数；② **每一节**的页面设置（纸张/页边距/页眉页脚引用）
     必须与模板某节一致（新增的实验节必须照模板复制，不能自起一套版式）。

### 同步位置

- `scripts/check_docx.py`、`scripts/docx_fill.py`、`SKILL.md` §7 已知边界表、`README.md` 已知边界段。

## 3.0.2 — 2026-12-10

### 新增：docx → PDF 转换脚本

- 新增 `scripts/docx_to_pdf.py` —— **docx → PDF** 交付物（LibreOffice headless + 独立 profile）
  - 用法：`python scripts/docx_to_pdf.py <src.docx> [--out-dir <目录>] [--timeout 120] [--json]`
  - 成功：打印目标 PDF 的**绝对路径 + 字节数**，退出码 0
  - 失败 / 超时：非 0 退出码，并**原样打印 soffice 的 stdout / stderr**
- 补齐三处「已知边界表写了路径、却没有实现」的缺口：
  - 独立 profile 必带（否则静默无产出、退出码 -1）
  - **stderr 的 `Could not find platform independent libraries <prefix>` 是无害噪声**
    （清空 PYTHONHOME/PYTHONPATH 也会出现）——**绝不据此判失败**
  - 成败只看「退出码 = 0」+「PDF 落盘且大小 > 0」两条
- 超时保护：soffice 挂死时**强杀整棵进程树**（`soffice.exe` 只是启动器，真正干活的是 `soffice.bin`）
- PowerShell 侧配套坑也记进 §7：`Start-Process -PassThru` **必须先取一次 `.Handle`**
  才能在 `WaitForExit()` 后读到真实退出码；**不能用 `-Wait`**（soffice 挂死时会无限阻塞）

### 同步位置

- `SKILL.md` §6 scripts 索引 + §7 已知边界表、`README.md` 目录结构、
  `tests/check_structure.py` 关键文件清单 —— 同步更新。

## 3.0.1 — 2026-12-09

### 已知边界表：补全「Word COM 写新文件」的全貌

- 原表只写了 `SaveAs()` / `SaveAs2()` 挂死。**2026-12-09 实测发现 `ExportAsFixedFormat()`（导 PDF）
  与 `PrintOut()`（打印）同样挂死**，且 txt / rtf / docx / 旧版 `.doc` / Flat OPC 全中 ——
  判据是「**写不写新文件**」，不是「什么格式」（给非法目标路径会立刻报错返回，给合法路径才挂；
  `Documents.Open` 只读与就地 `Save()` 都正常，0.1~1.4 s）。
- 表里补上**「docx → pdf 走 LibreOffice headless（须带独立 profile）」**这条本机唯一可用路径。
- 新增两条：①「**动手前先查已知坑**」（同类任务的坑早写在记忆与本表里，先 grep 再动手）；
  ②「**验证性操作先 `Copy-Item` 到副本**」（别在原始文件上试写）。

### 同步位置

- `SKILL.md` §7 已知边界表、`README.md` 已知边界段 —— 两处同步更新。

## 3.0.0 — 2026-12-08（开源首版）

**这一版把「个人信息」彻底从 skill 本体里拆出去**，让仓库可以公开。

### 拆分：档案从本体里独立出来

- 新增 `references/profile.local.md` —— **每个使用者自己的档案**（身份 + 本机环境），
  在 `.gitignore` 里，**不入库、不外传**
- `references/profile.md` 降级为**模板**（字段空位 + 用法说明），所有人共用一份
- 档案查找顺序：`$COURSEWORK_PROFILE` → `~/.config/coursework/profile.md` →
  `references/profile.local.md` → `references/profile.md`（模板）

### 建档：两档分开填

- 新增 `scripts/init_profile.py`
  - `--probe`：**Agent 自己探**本机环境（操作系统 / 主机名 / 用户名 / WSL / 终端 / 工具链），
    全部只读命令
  - `--name/--student-id/--class/--major/--college/--school`：写**用户填**的身份信息
  - 无参数：交互式
- SKILL.md 新增 **§0.8 首次使用 · 建档**：身份信息**一次性问完 6 项**，之后不再问

### 脚本去硬编码

| 改动 | 说明 |
|---|---|
| `docx_fill.load_profile()` | 改为按查找顺序找档案；`PROFILE_FALLBACK` 不再含任何真值 |
| `docx_fill.resolve_deliver_name()` | 档案里没填的字段**跳过替换**（不再把占位词删成空串） |
| `docx_fill._score_doc()` | 成品判定改用**档案里的值**，不再写死某人的姓名学号 |
| `make_shot_spec.py` | 提示符用户名/主机名改为**自探** |
| `cleanup_pending.py` | 删除通道改为**通用可恢复删除**（`TRASH_CMD` → `trash`/`trash-put` → `gio trash` → Windows 回收站），不再写死某台机器上的删除器路径；都不可用时**报错不静默删** |

### 规则内联（外部用户拿不到私有记忆里的细则）

- 新增 `references/caption-standard.md` —— 图题注规范（CY/T 171—2019）全文
- SKILL.md 里原本指向外部记忆的题注细则、沉淀落点等表述，改为自足表述

### 随仓走的门禁

- `tests/check_no_pii.py` —— 个人信息 / 内部黑话 / 教学材料扫描（工作树 + git 全历史 + commit 身份），
  **命中即非零退出**。禁词表用 base64 存，避免脚本自己被判成命中
- `tests/check_structure.py` —— frontmatter / 关键文件 / **个人档案未被提交** / 语法自检

### 其它

- frontmatter `owner` 改为 GitHub ID；`metadata.profile` 指向 `profile.local.md`，
  另加 `profile_template`
- README：中文为主，说明**主要面向计算机专业学生**（与 pixel-shot 配套），
  其它专业可用但弱，并给出「其它专业怎么改」的位置
- MIT License
