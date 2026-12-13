---
name: coursework
description: "作业/实验全流程：接到作业要求后从自行发现 → 转档 → 写内容 → 自动出图 → 自动插图 → 改名 → 给提交清单，一路做完；中途只反问两件事 —— 缺环境时给三个方案让他选、开工前问一次截止日期。用于实验报告（docx 模板填充）、代码作业（写码+真跑+截图）、以及其他课程作业。界面截图由本 skill 自动加载 companion skill `pixel-shot` 生成。Use when 说「完成这个作业」「帮我完成这个实验」「这份实验报告」「作业要求如下」或直接甩来作业要求。Not for 求职、PPT。"
version: 3.1.0
metadata:
  tags: [coursework, assignment, lab-report, screenshot, delivery]
  owner: JolieWu591
  companion_skill: pixel-shot
  profile: references/profile.local.md
  profile_template: references/profile.md
---

# coursework · 作业/实验全流程

用户说「完成这个实验/作业」，从发现模板到交付清单一路做完。**不硬编码工作目录**，工作区 = 当前会话工作目录。

## 0. 强制触发与开口纪律

- **触发**：说「完成这个作业/实验」「这份实验报告」「按模板填」或甩来作业文档/模板/截图/老 `.doc` → 立即开工（老 `.doc` 先走 §0.5 转档）。
- **只反问两件事**：① 缺环境时给**三方案**让选（§2 铁律 1）；② 开工前问一次**开始日期 + 截止日期**（规范见 `pixel-shot`《时间轴》：用户已说不问，材料写了确认一次，都没写才问）。其余一律不反问，信息不全先按已有开工再列缺项。
- **交付前先报四行层级**：【这是什么】/【会产出什么】/【落在哪】/【不会产出什么】；成品已存在时**更新而非重写**。

## 0.5 第 0 步与基础约定

- **模板定稿（`.doc`/`.docx` 统一跑）**：`python scripts/doc_to_docx.py <src> --out-dir <目录>` —— `.doc` 自动走 LibreOffice headless（独立 profile，禁 Word COM）转 `.docx`；两者均按 `resolve_deliver_name()` 替换占位词（权威表在 `references/profile.local.md`，保留原文件名其余字符，源文件不动）并跑保真度闸门。
- **工作区自发现**：`survey_workspace()` 只扫当前目录，绝不翻历史目录（打分判据与首次建档见 `references/docx-fill-playbook.md`）。
- **身份档案**：`references/profile.local.md`（首次缺失才跑 `init_profile.py --probe` + 一次问完 6 项；不入 Git 仓）；课程名每次按作业填，不进档案；环境实行**作业要求优先 + 本机补全**两层叠加。

## 1. 五条铁律

1. **缺环境给三方案（不替用户决定）**：① 不装（模拟出图但提交物零破绽）；② **装，先留着（默认推荐）**——隔离安装不动 PATH，待删项记进 `<工作区>\.cleanup_pending.json`（`scripts/cleanup_pending.py` 跨会话可续），**交付时主动问「这次满意吗？」**，说满意才当场走系统回收站清理并回报，要改则原地重做不重装；③ 装并保留（记入 `profile.local.md`）。本机已有工具直接用不问。
2. **一切 AI 生成**：内容、代码、界面截图全生成，不依赖真机跑。
3. **产出物最小化**：只留交付物 + 规格 JSON（中间产物记入 `.cleanup_pending.json` 待确认满意后清）。
4. **成品无痕**：提交物像本人手动完成，绝不留「模拟/没装/AI 生成」痕迹；诚实说明只留汇报里。
5. **自动出图 + 插图 + 先判适配性**：需界面截图时自动加载 `pixel-shot`（终端/vim/常见桌面应用/配置适合；照片/非 vim 编辑器 UI/流程图不适合，换 `gemini-api image`/SVG/不配图；生图额度不足/402 不重试）。

## 2. 类型路由表

| 类型 | 判据 | 路径 |
|---|---|---|
| **A 实验报告** | 有 docx/doc 模板 + 正文/填表 | §3.A（自动调 `pixel-shot`） |
| **B 代码作业** | 写程序 + 运行 + 提交代码和截图 | §3.B（自动调 `pixel-shot`） |
| **B′ 只要代码+截图** | 无正文要求，只要代码与截图 | **直接用 `pixel-shot`**（仍按《时间轴》问起止日期） |
| **C 其他文档** | 其余 | §3.C 通用文档流程 |

## 3. 核心流水线

### 3.A 实验报告
1. **转档与勘查**：跑 `doc_to_docx.py` → 环境两层叠加判定 → 按 `pixel-shot`《时间轴》取 `(S, T, N)`（交付文档日期统一取回退后末张时间戳 `E`）→ 用 `survey_format_requirements()` 查材料格式要求（优先级：材料要求 > 模板自身 > 本约定；详见 `references/docx-fill-playbook.md`）。
2. **语义分层与参数推导**：`scan_headings` / `classify_sections`（信息区不动、复现区示例全换、题目行与小标题行保留、`截图N` 占位坑替换、封面校徽不动）；`derive_content_width` / `detect_caption_convention` 现场推导不写死。
3. **填表与补正文**：`DocxEditor` 填表（内置格式快照还原防拆封面）→ `collect_named` / `fill_code_blocks` 按引用补正文与总结（补断句残留）。
4. **自动出图与题注**：加载 `pixel-shot`（`plan_times` → `shoot.py` → `contact_sheet.py`）→ 插图并配规范题注（CY/T 171—2019：`图+编号+说明`，图下居中，字号小于正文，同文档分隔符不混用；细则见 `references/caption-standard.md`）。
5. **校验与交付**：先用原模板基线对比跑 `check_docx.py` → 报完整路径清单 → **主动问「这次满意吗？」**。

### 3.B 代码作业 & 3.C 其他文档
- **3.B**：先查本机工具链真编译运行（Java 顺手验 `javac --release 8`）→ `make_shot_spec.py` 抓真实输出调 `pixel-shot` 出图与联表自检 → 交代码 + 序号截图。
- **3.C**：按通用文档规则与格式优先级交付。

## 4. 产物落点与 scripts 索引

落点（全部在当前工作区，不硬编码路径）：成品放模板同目录（自动改名）；截图放 `<模板目录>\截图\01-xxx.png`；规格放 `screenshot_spec.json`；待删清单一律放 `<工作区>\.cleanup_pending.json`；联表自检图放临时目录不混入交付。

| 脚本 | 用途 |
|---|---|
| `scripts/doc_to_docx.py` | 第 0 步：`.doc`/`.docx` 分流转档 + 改名 + 保真闸门 |
| `scripts/docx_to_pdf.py` | LibreOffice headless（独立 profile）转 PDF，只看退出码+产物 |
| `scripts/docx_fill.py` | 探索/命名/填表/语义分层/图宽题注推导/格式保护/几何还原库 |
| `scripts/check_docx.py` | 交付前客观校验（表/断句/题注/格式/封面/模板残留/装饰图） |
| `scripts/make_shot_spec.py` | 从真实命令输出生成 `pixel-shot` 规格 JSON |
| `scripts/cleanup_pending.py` | 跨会话待删清单（`add`/`list`/`apply`，走可恢复回收站） |
| `scripts/init_profile.py` | 自探本机环境 + 写入 `references/profile.local.md` |

## 5. Top-5 高频坑与自修判据

1. **Word COM 写新文件必挂死** → `docx→pdf` 与 `.doc→.docx` 一律 LibreOffice headless + 独立 profile；soffice 只看退出码与非空产出，忽略 stderr 噪声。
2. **下标漂移** → 先抓 `para._p` / `collect_named()` 引用，禁止数字下标操作。
3. **填表丢段落格式拆封面** → 必须走 `DocxEditor` 快照还原；日期勿填进 `sectPr` 载体段。
4. **`截图N` 是坑不是规范** → 替换成国标题注，不模仿；图宽与题注每次从模板现场推导。
5. **公开仓 PII 红线** → 启用 `.githooks/pre-commit`（`tests/check_no_pii.py`），红灯禁提交。

*完整 30+ 踩坑与 B1–B20 细节见 `references/pitfalls.md`。*

**自修与沉淀判据**：发现脚本 bug 当场修并跑门禁；**A 类**（用户明说 / 国标 / 工具验收口径）可沉淀进 skill 或参考文档，**B 类**（单次模板推导数值与个案）绝不写死；「本来就能做到的能力」不要写成死规则。

## 6. 参考资料（按需读取）

- `references/docx-fill-playbook.md` —— 自探索打分、建档、两条优先级链、语义分层与格式保护
- `references/caption-standard.md` —— CY/T 171—2019 插图题注完整规范
- `references/pitfalls.md` —— Word/LibreOffice/B1–B20/PII 全量踩坑表
- `references/profile.local.md` —— 本机身份与环境档案（仅本机，不入库）
