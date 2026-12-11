# 更新记录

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
