# Course Objective Attainment Report Skill

**高校课程目标达成情况分析及持续改进报告自动化生成技能（AI Agent Skill）**

只需向 AI Agent 提供 **卷二成绩登记表（`.xls` / `.xlsx`，含平时考核与期末实践得分表）**，即可一键完成数据清洗、多班级成绩聚合、分目标达成度验算、学生自评问卷合理分布拟定、Excel 原生风格统计图表绘制、**去 AI 味**教学反思撰写，并同步产出：
1. 排版严丝合缝对齐学院规范的 **《课程目标达成情况分析及持续改进报告.docx》**（内置 `9.1 矩阵内课程` 与 `9.2 矩阵外课程` 双模板自动路由）；
2. 带全套动态公式（`AVERAGE` / `SUM` / `ROUND` / `MIN`）备查存档的 **《课程目标达成度计算表格.xlsx》**。

---

## ✨ 核心特性

- **双模板自动判定**：内置**数据科学与大数据技术、人工智能两个本科专业**的课程标准知识库（共 88 门）及完整培养方案毕业要求与对应关系矩阵，自动精准选用 **9.1 模板** 或 **9.2 模板**。
- **多班级自动合并**：同一门课有多个教学班或多位任课教师时，支持一次性传入多份成绩单，自动合并常规实考学生并剔除自修单列卷与缺考/缓考/取消成绩记录。
- **期末子项满分错位强拦截**：自动校验各课程目标绑定的期末实践评分维度满分之和是否严格等于权重对应满分，彻底杜绝手工套用旧 Excel 计算表时常见的“错列折算”与“总达成度忘改模板旧值”等隐患。
- **原生态图表与跨页表格优化**：
  - 自动绘制 **3 张达成度柱状图**（严格复刻 Excel 原生紧凑纵轴自动缩放算法，突出目标间对比）与 **带 `0.7` 红色达标阈值线的学生个体达成度点状图**；
  - 跨页表格**不重复添加表头**，并自带防孤立表头保护与动态总页数页脚域（`第 X 页 共 Y 页`）。
- **一线教师自然文风（去 AI 味）**：内置严格的文风约束，杜绝在分析与持续改进正文中密集堆砌括号、具体均分和机械套话，将数据短板转化为流畅平实的教学定性表述。

---

## 🚀 快速安装指南（同事迁移安装三选一）

> **前置环境**：电脑已安装 **Python 3.8+**（或 Anaconda）与 **Git**。兼容 **Google Antigravity、WorkBuddy、Claude Code、Cursor、Trae、Codex** 等支持 `SKILL.md` 规范的 AI Agent。

### 方式一：最简单 —— 复制一句话发给你的 AI Agent 自动安装（推荐）

**通用 AI Agent（Antigravity / Claude Code / Cursor / Trae / Codex）：**

```text
请帮我把 GitHub 仓库 https://github.com/hanyu19951207/Course-Objective-Attainment-Report-Skill 克隆安装到我的全局技能目录 ~/.agents/skills/course-attainment-report 中，并帮我执行 pip install -r requirements.txt 安装好 Python 依赖。
```

**WorkBuddy 专用安装提示词：**

```text
请帮我把 GitHub 仓库 https://github.com/hanyu19951207/Course-Objective-Attainment-Report-Skill 克隆安装到我的 WorkBuddy 技能目录 ~/.workbuddy/skills/course-attainment-report 中，并帮我执行 pip install -r requirements.txt 安装好 Python 依赖。
```

*(注：如果是 Windows 且 `~/.workbuddy/skills` 尚未创建，请让 WorkBuddy 自动创建该目录；克隆完成后确认 `~/.workbuddy/skills/course-attainment-report/SKILL.md` 存在即可。)*

### 方式二：命令行一键安装（安装一次，所有文件夹永久可用）

**Windows（打开 PowerShell，任选其一运行）：**

```powershell
# 一行远程自动安装（推荐）
irm https://raw.githubusercontent.com/hanyu19951207/Course-Objective-Attainment-Report-Skill/main/install.ps1 | iex

# 或分步克隆安装
git clone https://github.com/hanyu19951207/Course-Objective-Attainment-Report-Skill.git "$HOME\.agents\skills\course-attainment-report"
powershell -ExecutionPolicy Bypass -File "$HOME\.agents\skills\course-attainment-report\install.ps1"
```

*(注：如果你使用的是 WorkBuddy，可在脚本后加上 `-Scope WorkBuddy`；使用 Claude Code 加上 `-Scope Claude`；如果只想安装到当前项目目录，加上 `-Scope Workspace`。也兼容 `npx skills add hanyu19951207/Course-Objective-Attainment-Report-Skill`。)*

**macOS / Linux（打开终端运行）：**

```bash
git clone https://github.com/hanyu19951207/Course-Objective-Attainment-Report-Skill.git ~/.agents/skills/course-attainment-report
bash ~/.agents/skills/course-attainment-report/install.sh
```

### 方式三：免 Git 手动下载 ZIP 安装

1. 点击本页面右上角绿色 **`Code`** 按钮 $\rightarrow$ **`Download ZIP`**；
2. 解压并重命名文件夹为 `course-attainment-report`，放入你的用户目录下的 `.agents/skills/` 中：
   - Windows 路径：`C:\Users\<你的用户名>\.agents\skills\course-attainment-report`
   - macOS 路径：`~/.agents/skills/course-attainment-report`
3. 在该文件夹打开终端运行一次依赖安装：
   ```bash
   pip install -r requirements.txt
   ```

---

## 📖 日常使用方法

安装完成后，把你的成绩登记表（`.xls` 或 `.xlsx`）拖进工作区文件夹，直接对 AI Agent 说：

> **示例 1（已收录专业课程，如数据科学与大数据技术、人工智能本科）：**
> “帮我根据 `2025-2026-2-B083861-《机器学习》卷二成绩登记表.xls` 生成一份课程目标达成情况分析及持续改进报告，课程负责人是张老师，任课教师是张老师、李老师。”

> **示例 2（多班级合写同一份报告）：**
> “这是本学期《数据库原理*》1班和2班的两份卷二成绩登记表，请合并所有班级数据帮我出一份课程目标达成度报告和计算表。”

> **示例 3（其他专业课程，如人工智能、计算机科学与技术、软件工程等）：**
> 将你所在专业的 **《专业培养方案.pdf》** 和 **《课程标准.docx》**（或单门课教学大纲）一并放入工作区文件夹，对 Agent 说：
> “这是我们专业的培养方案、课程标准和《XXX》成绩登记表，请帮我生成课程目标达成度持续改进报告。”

*(如果你想把其他整本专业的《课程标准.docx》永久导入本地知识库，也可以运行：)*
```bash
python scripts/extract_curriculum.py --undergrad-docx "你的专业本科课程标准.docx"
```

---

## 📂 仓库目录结构

```text
Course-Objective-Attainment-Report-Skill/
├── SKILL.md                          # Agent 核心工作流指令与去 AI 味文风规范
├── README.md                         # 安装与使用说明文档
├── requirements.txt                  # Python 依赖清单
├── install.ps1                       # Windows 一键迁移安装脚本
├── install.sh                        # macOS / Linux 一键迁移安装脚本
├── scripts/
│   ├── generate_report.py            # CLI 统一入口 (lookup / inspect / analyze / render)
│   ├── grade_analyzer.py             # 多班成绩清洗、防错强校验、问卷拟合与原生图表绘制
│   ├── report_renderer.py            # Word 双模板渲染、Excel 动态公式计算表与全文自检
│   └── extract_curriculum.py         # 课程标准 Word 文档批量结构化提取工具
├── resources/
│   ├── curriculum_db.json            # 结构化培养方案毕业要求矩阵与课程标准知识库
│   └── templates/                    # 内置脱敏版 9.1（矩阵内）与 9.2（矩阵外）官方模板
│       ├── template_9_1_in_matrix.docx
│       └── template_9_2_out_matrix.docx
├── references/
│   └── config_schema.md              # 课程报告配置 JSON 结构说明
└── examples/
    └── python_example_config.json    # 示例课程配置文件
```

---

## 🔒 隐私与数据安全说明

本仓库 `.gitignore` 已默认拦截所有 `.xls`、`*成绩单*`、`*成绩登记表*`、`*达成度计算表格*.xlsx` 与 `*持续改进报告*.docx`，所有成绩核算与文档渲染 **100% 在教师本地电脑离线 Python 环境中执行**，不会上传任何学生学号、姓名或成绩隐私数据。
