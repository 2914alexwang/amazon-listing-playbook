# Amazon Listing Playbook (Agent Skill)

一套可直接安装到 AI Agent 的**亚马逊（Amazon US）新品 Listing 全流程实操技能包**，将从 0 到 1 上架拆解为 **9 个阶段、17 张表（T00–T16）**，并内置 **2026 最新合规硬规则**、**Full / Lite 双轨模式** 以及 **全平台自动化校验与标红脚本**（Windows / macOS / Linux 通用）。

---

## 核心特性

- **防幻觉证据分级（A–E 级）**：严禁 AI 编造实测尺寸、材质牌号或未持有的 UL/ETL/FCC 认证。
- **双轨模式 + 类目弹性开关**：
  - **Full Mode（核心新品/旗舰款）**：3 对话 × 2 门禁，完整产出 13 子表工作簿、A/B 双版文案、商标/专利查重记录与 100 分验收表。
  - **Lite Mode（测款/老品微调）**：单对话 15 分钟快跑出稿 + 自动脚本校验标红。
  - **开关 A（配件/兼容类）vs. 开关 B（通用标品类）**：配件类强制执行第三方品牌前只用 `compatible with` / `replacement for`（禁用 `for` / `fits` / 裸写）+ 灵活拆分共现埋词 + 描述末尾免责句。
- **2026 硬规则自动化校验（零肉眼数字符）**：
  - 标题 `≤75` 字符、同词 `≤2` 次；亮点 `≤125` 字符；五点 `10–500` 字符（建议 `200–400`）且 `Label: ` 后强制大写、结尾无标点；描述 `≤2000` 字符；后台 ST `≤250` 字节。
  - 提供全平台纯 Python 校验脚本 `scripts/check_listing.py`（零第三方依赖），以及一键生成 13 子表与关键词标红三件套（Excel / HTML / Markdown）的配套脚本。

---

## 一键安装（支持主流 AI Agent 工具）

将仓库克隆到你使用的 AI 工具的 `skills/` 目录即可自动生效（将 `2914alexwang` 替换为实际 GitHub 用户名）：

### 1. Antigravity（全局生效）
```bash
git clone https://github.com/2914alexwang/amazon-listing-playbook.git ~/.gemini/config/skills/amazon-listing-playbook
```
*(Windows PowerShell 可将 `~/.gemini` 写为 `$env:USERPROFILE\.gemini`)*

### 2. Claude Code（全局生效）
```bash
git clone https://github.com/2914alexwang/amazon-listing-playbook.git ~/.claude/skills/amazon-listing-playbook
```

### 3. Codex CLI（全局生效）
```bash
git clone https://github.com/2914alexwang/amazon-listing-playbook.git ~/.codex/skills/amazon-listing-playbook
```

### 4. 团队项目级共享（Antigravity / Cursor / 多工具通用）
直接克隆到任意工作区根目录下的 `.agents/skills/` 中并提交到团队仓库：
```bash
git clone https://github.com/2914alexwang/amazon-listing-playbook.git .agents/skills/amazon-listing-playbook
```

---

## 安装 Python 依赖（仅生成/写入 Excel 时需要）

> 纯校验脚本 `scripts/check_listing.py` **零第三方依赖**，有 Python 3.8+ 即可直接跑。  
> 若需使用 `build_workbook.py`（建 13 子表）和 `write_listing.py`（标红写回 Excel），安装 `openpyxl` 即可：

```bash
pip install -r requirements.txt
```

---

## 30 秒验证安装成功

在仓库根目录运行自带的合规样例测试：

```bash
python scripts/check_listing.py \
  --path assets/listing-fields.example.json \
  --brand-terms "Square D" QO Homeline \
  --forbidden-brands Siemens Eaton Murray GE
```

看到 `Result: 0 fail, 0 warn` 即表示脚本工作正常。

---

## 怎么开始用？

安装后，在你的 AI 对话框里直接说：

```text
用 amazon-listing-playbook 帮我做 SKU：<你的SKU> 的 listing，项目资料目录在 <你的本地目录>。
当前模式：<Full Mode / Lite Mode>，类目开关：<开关 A：配件兼容类 / 开关 B：通用标品类>。
先完成 Phase 0–4（身份锁定、背调、竞品池、评论痛点、ABA），等我确认后再进 Phase 5。
```

更多开箱即用的分步提示词与 Lite 单对话快跑模板，见 [`references/10-AI实操指南与双轨模式.md`](references/10-AI实操指南与双轨模式.md)。

---

## 仓库目录结构

```text
amazon-listing-playbook/
├── SKILL.md                           # Agent Skill 标准入口（自动触发与全局硬规则）
├── README.md                          # 安装与使用说明
├── requirements.txt                   # Python 依赖（openpyxl）
├── LICENSE                            # MIT 开源协议
├── scripts/
│   ├── check_listing.py               # 全平台纯 Python 硬校验脚本（零依赖）
│   ├── check-listing.ps1              # Windows PowerShell 备选校验脚本
│   ├── build_workbook.py              # 一键生成 13 子表竞品分析工作簿
│   └── write_listing.py               # 关键词标红写回 Excel + 导出 HTML/MD
├── assets/
│   ├── listing-fields.example.json    # 2026 规范 0-fail 字段样例
│   └── 背调提示词-填空版.md            # 代理内置五轮背调模板
└── references/
    ├── 00-快速开始.md                 # 跨平台命令与新手上手指南
    ├── 01-表格清单与获取路径.md        # 17 张表（T00–T16）全清单
    ├── 02-背调.md                     # 身份锁定与 8 章背调骨架
    ├── 03-评论与痛点.md                # 1–3★ 评论清洗与痛点转卖点
    ├── 04-ABA品牌分析.md              # ABA 月表+双周表判级
    ├── 05-竞品分析工作簿.md            # 13 子表结构说明
    ├── 06-关键词定级与落位.md          # 唯一主词与落位预算规则
    ├── 07-文案规范2026.md             # 2026 标题/亮点/五点/描述/ST 细则
    ├── 08-侵权与合规审查.md            # 商标/专利/版权/认证排查与免责句
    ├── 09-验收清单.md                 # 100 分验收表与上架后 14 天复盘
    └── 10-AI实操指南与双轨模式.md      # Full 3对话 / Lite 单对话一键复制提示词
```

---

## License

MIT License. 欢迎自由下载、Fork 与按自身类目二次定制。
