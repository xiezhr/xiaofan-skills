<div align="center">

# 🧰 xiaofan Skills

#### 自己日常使用的一些实用 AI Skill，开源在这里

[![License](https://img.shields.io/badge/License-MIT-3B82F6?style=for-the-badge)](./LICENSE)
[![Skills](https://img.shields.io/badge/Skills-1-10B981?style=for-the-badge)](#-skills)
[![AgentSkills](https://img.shields.io/badge/AgentSkills-Standard-8B5CF6?style=for-the-badge)](https://agentskills.io)

![Claude Code](https://img.shields.io/badge/Claude_Code-Skill-D97706?style=flat-square&logo=anthropic&logoColor=white)
![Codex](https://img.shields.io/badge/Codex-Skill-10B981?style=flat-square&logo=openai&logoColor=white)
![OpenCode](https://img.shields.io/badge/OpenCode-Skill-3B82F6?style=flat-square)
![OpenClaw](https://img.shields.io/badge/OpenClaw-Skill-8B5CF6?style=flat-square)

</div>

这些都是在自己项目里实际用过一段时间的技能，确实能提升效率，才整理出来开源。没有什么花哨的功能，就是几个挺实用的工具。

这里的每个 Skill 都是 Agent 能直接加载的结构化指令集，遵循 [Agent Skills](https://agentskills.io) 开放标准。Claude Code、Codex、OpenCode、OpenClaw 都能安装使用。

---

## 📋 目录

| 名字 | 一句话 | 说明 |
|---|---|---|
| 📊 [**db-doc-generator（数据库文档生成器）**](#-db-doc-generator数据库文档生成器) | 连接数据库自动生成格式化的 Excel 表结构文档，支持 Oracle/MySQL/PostgreSQL/SQLite | 支持增量更新、差异对比、4种模板风格、飞书同步 |

---

## 📦 安装方式

在 Claude Code、Codex、OpenClaw 等支持 Skill 的 Agent 里，直接说：

```
帮我安装这个 skill：https://github.com/xiezhr/xiaofan-skills/tree/main/db-doc-generator
```

Agent 会自己 clone 到对应目录，不用你操心路径。

---

## ✨ Skills

<a id="-skills"></a>

<table>
<tr><td>

### 📊 db-doc-generator（数据库文档生成器）

> *"数据库表结构文档化这件事，过去要手动整理，现在一个 skill 就够了。"*

连接 Oracle / MySQL / PostgreSQL / SQLite 数据库，自动提取全量表结构元数据，与旧文档（可选）对比合并业务注释，生成格式化的 Excel 表结构文档。

**它能做什么**

- 支持 4 种主流数据库（Oracle、MySQL、PostgreSQL、SQLite）
- 生成 Excel 文档（每表一个 Sheet，表目录含超链接跳转）
- 增量更新（新增表/字段蓝色标注，唯一索引绿色背景）
- 内置 4 种 Excel 模板风格（经典商务蓝、极简线条、深灰紧凑、清新绿白）
- 支持变更检测（对比当前元数据与基线，输出结构化差异报告）
- 支持飞书同步（电子表格/在线文档/多维表格三种方式）

**怎么触发**

```
生成数据库表结构文档
整理 Oracle 数据库的表结构
更新数据库文档（有旧文档时）
数据库变更检测
同步表结构到飞书
```

**使用示例**

```bash
# 全新生成（无旧文档）
python scripts/generate_doc.py \
    --conn "mysql://root:pass@localhost:3306/mydb" \
    -o 输出文档.xlsx

# 增量更新（有旧文档）
python scripts/generate_doc.py \
    --conn "oracle://user/pass@host:1521/service" \
    -d 旧文档.xls \
    -o 输出文档.xlsx

# 使用极简线条模板
python scripts/generate_doc.py \
    --conn "sqlite:///D:/data.db" \
    -o 输出.xlsx \
    --template minimal
```

**🌐 跨平台**：Claude Code · Codex CLI · Cursor · OpenCode · Cline · Windsurf

→ [SKILL.md](./db-doc-generator/SKILL.md)

</td></tr>
</table>

---

## 🌟 关于

我是 xiaofan，分享一些实用的 AI 工具和技能。

这些 skill 都是自己日常在用的，开源出来如果对你有帮助，给个 ⭐ 就行。有问题或建议，欢迎在 Issues / Discussions 里提出。

---

<div align="center">

[MIT License](./LICENSE) · 自由使用 / 修改 / 再分发

Made by [@xiezhr](https://github.com/xiezhr)

</div>
