# coursework · 作业/实验全流程（Agent Skill）

把一次性作业固化成一条可重复的流水线：**你只需要说「完成这个实验」，剩下的 Agent 全部做完。**

从接到作业要求 → 自己在工作区认出模板和资料 → 转档 → 补正文 → 自动出图 → 插回文档并配题注 → 按占位词改名 → 给你一份提交清单，**全程不反问**（只在两个地方停下来问你，见下）。

> **配套件：[`pixel-shot`](https://github.com/JolieWu591/pixel-shot)** —— 界面截图渲染引擎。
> coursework 的实验报告流程**强烈建议配合它用**：终端 / vim / 代码编辑器的截图由它生成，
> 命令行文字 100% 准确，不会把 `vsftpd` 写成 `vsftpld`。

---

## 面向谁

**主要面向计算机专业的学生。** 原因很实在：这套流程的默认场景就是
「实验报告模板（docx）+ 终端/代码操作截图」—— 计算机专业的实验课基本都长这样，
配上 `pixel-shot` 之后整条流水线是闭环的。

**其它专业也能用**（实验报告模板、图表编号、文档排版这些能力是通用的），但效果会弱一些：
界面截图那块对非计算机专业用处不大，遇到没有模板、需要从零写文档的作业也更吃力。

**欢迎二开。** 不同专业的实验报告结构、章节划分、题注约定都不一样，
改 `references/` 里的规范和 `SKILL.md` 里的规则表就能适配你自己的课。
下面「其它专业怎么改」一节写了大致位置。

---

## 安装

### 方法一：skills CLI（推荐）

```bash
npx skills add JolieWu591/coursework
```

配套件一起装（**要装**，不然出图那步没有渲染引擎）：

```bash
npx skills add JolieWu591/pixel-shot
```

> 安装前可以先看看里面有什么：`npx skills add JolieWu591/coursework --list`

### 方法二：git clone（手动）

把仓库 clone 到你的 agent 的 skills 目录：

- **MiniMax Code**：`~/.minimax/skills/`（Windows：`%USERPROFILE%\.minimax\skills\`）
- **Claude Code**：`~/.claude/skills/`（Windows：`%USERPROFILE%\.claude\skills\`）
- **其它 agent**：目录名按你所用 agent 的说明来


```bash
git clone https://github.com/JolieWu591/coursework.git <你的 skills 目录>/coursework
git clone https://github.com/JolieWu591/pixel-shot.git <你的 skills 目录>/pixel-shot
```

### ★ 装完启用 pre-commit 闸门（强烈建议）

仓库自带一道**个人信息闸门**（`tests/check_no_pii.py`）：提交前扫一遍个人信息与密钥，
红了就**拦下这次提交**。2026-12-11 实测：只靠「手动跑」是不够的 ——
那次闸门明明报了红（命中真实学号 + 姓名），提交却照样推到了公开仓。

```bash
cd <你的 skills 目录>/coursework
git config core.hooksPath .githooks     # 启用（只需做一次）
```

启用后：**PII 扫描红 ⇒ 提交根本产生不了**。
（钩子放在仓内 `.githooks/` 而不是 `.git/hooks/`，因为 `.git/hooks/` 不进版本库，
且在 Windows 上没有可执行位时会被 git **静默跳过**。）

---

## 首次使用：建一次档

这个 skill 需要知道**你是谁**（姓名、学号、班级、专业、学院、学校），
因为这些要填进实验报告的封面表，也要把模板文件名里的 `学号-姓名` 换成真实值。

**分两档，来源不同：**

| 谁来填 | 内容 | 怎么来 |
|---|---|---|
| **Agent 自己探** | 操作系统、主机名、系统用户名、WSL 发行版与用户名、终端软件、已装工具链 | 跑只读命令探测，比问用户准 |
| **你填一次** | 姓名、学号、班级、专业、学院、学校 | Agent 一次性问你 6 项，之后**不再问** |

自动完成的方式：

```bash
# 1 · 探本机环境（Agent 做，只读）
python scripts/init_profile.py --probe

# 2 · 写身份信息（Agent 问完你之后做）
python scripts/init_profile.py --name "<姓名>" --student-id "<学号>" --class "<班级>" \
    --major "<专业>" --college "<学院>" --school "<学校>"
```

或者无参数跑 `python scripts/init_profile.py` 走交互式，自己填。

**档案存在 `references/profile.local.md`** —— 这份文件**在 `.gitignore` 里，不入库、不外传**。
仓内的 `references/profile.md` 只是模板，所有人共用一份。

> 不是学生 / 用不到学号班级？那两项留空即可，脚本会跳过，交付物里那项保持原样。

---

## 它会做什么

| 能力 | 说明 |
|---|---|
| **自己在工作区认模板** | 打分选出真正的实验报告模板、区分「步骤说明 / 课件 / 数据文件 / 已填好的成品」，**不问你文件在哪** |
| **老 `.doc` 自动转档** | 用 LibreOffice headless 转成 `.docx`（带独立 profile，避免静默失败），并跑保真度比对 |
| **按语义分层替换内容** | 模板里的信息区（实验目的/设备环境）**原样不动**，复现区的示例文字**全换成你自己的**，章节小标题保留，题目行保留 |
| **格式 100% 继承模板** | 插入段落前先快照段落格式、写完还原；封面不会被改坏、不会被拆成两页 |
| **参数从模板现场推导** | 图宽、题注约定**从当前模板量出来**，不写死上一份作业的数值 |
| **自动出图并插回** | 加载 `pixel-shot` 出终端/vim/桌面应用截图 → 联表自检 → 插图 → 配规范题注 |
| **交付物自动改名** | 文件名里的 `学号` `姓名` `班级` `专业` 逐词替换成档案里的真值，其余字符原样保留 |
| **交付前客观校验** | 表填没填 / 断句残留 / 题注连续且合规 / 封面未跨页 / 图后接题注 / 图宽统一 / 原模板未被动 |
| **缺环境给三个方案** | ① 不装（用出图模拟）② 装完先留着（默认）③ 装并保留 —— **不替你决定** |
| **装完先留** | 做完主动问一句「这次满意吗？」，你说满意才清；跨会话可续 |

### 只在两个地方停下来问你

1. **缺环境时** —— 装不装给你三个方案（选择题）
2. **开工前问一次时间** —— 「材料是哪天发下来的？截止日期是什么时候？」
   （这两个值是整条截图时间轴的唯一锚点；你主动说了就不问）

其余一律**先按已有信息开工**，把缺的列成清单让你补，不卡在提问上。

---

## 目录结构

```
coursework/
├── SKILL.md                      行为规范（Agent 读它执行）
├── README.md  LICENSE  CHANGELOG.md
├── references/
│   ├── profile.md                档案**模板**（所有人共用，无真值）
│   ├── profile.local.md          ★ 你的档案（**不入库**，建档后自动生成）
│   └── caption-standard.md       图题注规范（CY/T 171—2019）
├── scripts/
│   ├── init_profile.py           建档（--probe 自探本机 / 写身份 / 交互）
│   ├── docx_fill.py              docx 填充库（模板勘查、插段插图、填表改名）
│   ├── doc_to_docx.py            .doc → .docx 转档 + 保真度闸门
│   ├── docx_to_pdf.py            docx → PDF（LibreOffice headless + 独立 profile）
│   ├── check_docx.py             交付前客观校验
│   ├── make_shot_spec.py         从真实运行结果生成截图规格
│   └── cleanup_pending.py        待删清单（可恢复删除）
├── specs/（在 pixel-shot 那边）
└── tests/
    ├── check_no_pii.py           ★ 个人信息门禁（推之前必跑）
    └── check_structure.py        结构自检
```

---

## 依赖

| 依赖 | 用途 | 没有会怎样 |
|---|---|---|
| **Python 3.8+** | 跑脚本 | 必需 |
| **python-docx** | 读写 .docx | 必需（`pip install python-docx`） |
| **Chrome 或 Edge** | 无头渲染截图 | 出图那步用不了（`pixel-shot` 需要） |
| **LibreOffice** | `.doc` → `.docx`、**docx → PDF** | 只影响老 `.doc` 模板的转档 / 需要 PDF 交付物时的转档 |

---

## 其它专业怎么改

几个最常需要动的地方：

| 想改什么 | 改哪儿 |
|---|---|
| 实验报告的章节结构不一样 | `SKILL.md` §4.A 步骤 1.5 的**语义分层表**（信息区/复现区/题目行的划分规则） |
| 题注格式不合规范 | `references/caption-standard.md` + `scripts/check_docx.py` 的题注校验项 |
| 不用截图，只要文字 | 跳过 `SKILL.md` §4.A 步骤 5（出图），其余流程照走 |
| 表格封面结构不同 | `scripts/docx_fill.py` 的 `find_cover_blocks` / `cover_geometry` |
| 交付物命名规则不同 | `scripts/docx_fill.py` 的 `resolve_deliver_name` + 档案里的占位词表 |

改完记得跑一遍门禁：

```bash
python tests/check_no_pii.py
python tests/check_structure.py
```

---

## 已知边界

- **Word COM 凡「写新文件」会无限挂死** —— `SaveAs`/`SaveAs2`（txt/rtf/docx/旧版 .doc 全中）、**`ExportAsFixedFormat`（导 PDF）**、`PrintOut`（打印）都会挂（实测 300 s 不返回，CPU 空转、无弹窗、无异常）；**只有就地 `Save()` 正常**（0.1~1.4 s）。判据是「写不写新文件」，不是格式 —— 给非法路径会立刻报错，给合法路径才挂。
  ⇒ 产出 `.docx` 请直接用 python-docx；`.doc` 走「复制成新文件名 → 就地 `Save()`」；**docx→pdf 走 LibreOffice headless（需带独立 profile）**。
- **动手前先查已知坑**：Word/Office 自动化、docx→pdf 这类任务的坑**早写在记忆和本 skill 的已知边界表里** —— 先 grep 再动手，别从零重测（2026-12-09 白烧一小时重踩同一个坑）。
- **验证性操作先 `Copy-Item` 到副本**：别在原始文件上试写（同一天曾把源 docx 重存并嵌了字体，206 KB → 4.8 MB）。
- **孤立媒体部件**：用 python-docx 删掉图片 run 后，旧图片仍留在 docx 包内（不可见、无害，占几百 KB）。要彻底清掉得重写 zip，风险大于收益，一般不动。
- **模板的分页机制各不相同**（有的靠节分隔、有的靠空段落撑高）—— 所以「封面独占一页」这类做法**不写死**，一切从当前模板推导。
- **门禁 FAIL 要先分清「模板固有」和「我引入的」**（2026-12）—— 拿**原始模板自己**跑一遍 `check_docx.py --baseline <模板>` 当基线：模板自己就 FAIL 的项是**判定缺陷**，不是成品问题（实测三例：封面横幅只出现一次被判成内容图、封面预留的空日期槽漏算、分节符只比节数 ⇒ 任何「补实验」的交付物都被判 FAIL）。已修，见 CHANGELOG 3.0.3。
- **补实验类作业分节数必然 > 模板** —— 模板节数 =「模板里有几个实验就有几节」+ 1 节封面；老师要求「把缺的实验补上」⇒ 必然多节 ⇒ 判据不能是「节数相等」，要判「每节页面设置/页眉引用与模板某节一致 + 节数 ≥ 模板」。
- **转档（`.doc → .docx`）会改坏封面几何，而只比数量的保真闸门抓不到**（2026-12 实测）—— 三处：空段字号被撑大（10.5pt → 60pt）、封面表 `tblPr` 被钉死（`tblW=auto` → `6748 dxa` ⇒ 标签换行）、**紧邻承载 sectPr 的段之前的那段空段被吃掉**（模板预留的日期行没了）。⇒ `doc_to_docx.py` 现在转档后**按原件还原**并跑**几何闸门**（Word 只读）。详见 CHANGELOG 3.0.4 与 SKILL.md §7 的 B16–B20。
- **Word 与 LibreOffice 对「标点溢出右边界」处理不同** —— 首列差 0.8pt 放不下时，Word 压缩成单行、LibreOffice 换行 ⇒ **封面在 PDF 里被劈成两页**（模板自己的 PDF 也这样：8 页 vs Word 7 页）。⇒ 还原时把表的**右**内边距显式写成 0（左内边距保留 ⇒ 文字位置不动，Word 几何逐项不变）。

---

## 使用须知

- 这个 skill 帮你**把作业流程自动化**，但**内容与数据的真实性由你负责**。请遵守你所在学校的学术规范。
- 交付物里的个人信息来自你自己的档案；这些档案**只存在你本机**，不会随仓库外传。

---

## License

MIT — 见 [LICENSE](LICENSE)。欢迎 fork 与二次开发。

作者：[JolieWu591](https://github.com/JolieWu591)
