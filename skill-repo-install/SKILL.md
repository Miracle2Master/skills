---
name: skill-repo-install
description: |
  把从 GitHub 克隆下来的「一个大文件夹」拆开，将其中的 skill 拍平安装到 ~/.claude/skills/，安装成功后删除临时克隆目录。
  当用户提到：安装 skill 仓库、安装这个 git 仓库里的 skill、clone 下来怎么装、把 skills 装进本地、卸载这个仓库的 skill、
  删除克隆的 skill 文件夹、install skills from repo、skills repo install 时使用。
  也用于同名 skill 的覆盖/跳过/改名选择，以及安装后 /reload-skills 生效确认。
license: MIT
metadata:
  author: user
  version: "1.0.0"
---

# Skill Repo Install — 克隆仓库后拍平安装 skill

## 适用场景

用户从 GitHub 克隆或下载了一个仓库，仓库里有一个或多个 skill，但不能直接把整个文件夹放进 `~/.claude/skills/`，因为 Claude Code 只扫描一级目录，要求结构是 `~/.claude/skills/<skill名>/SKILL.md`。本 skill 负责把仓库里的 skill 逐个找出来、拷到一级目录、校验、清理。

## 硬性规则

1. **只用 `scripts/install_skills.py` 完成安装**，不要手工 `copy` 或临时拼 `mv`。脚本内含安全检查和去嵌套逻辑。
2. 目标目录固定为用户级 skills 目录，即 `~/.claude/skills/`，由脚本用 `Path.home()` 自行解析，不在任何地方写死用户名；不提供项目级安装选项。
3. **删除克隆目录只在全部安装成功之后执行**，且必须带 `--delete-src`。任何失败都保留现场。
4. 同名冲突默认 `--on-conflict ask`。脚本以退出码 2 返回待决清单时，必须先问用户选覆盖、跳过还是改名并存，不得自行覆盖。
5. 不要用 `python` 以外的解释器执行脚本；Windows 上统一 `python -I`，`-I` 会让脚本不读当前目录的 `json.py` 之类的同名模块。

## 标准流程

### 第 1 步：确认源目录

问清或直接定位克隆目录，例如 `~/Downloads/some-skill-repo`。先只读探测它是不是真有 SKILL.md：

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src "<克隆目录>" --dry-run
```

dry-run 会打印每个将被安装的 skill、来源路径、目标路径，以及冲突和 frontmatter 问题。注意：**安装目录名取自 SKILL.md frontmatter 里的 `name`**，不是源目录名；两者不一致时会自动拍平成 `name` 的值，并在计划里标出原名。

### 第 2 步：向用户汇报计划

把 dry-run 的结果转述给用户：装几个、分别叫什么、有没有同名冲突、有没有缺 description。冲突项要单独列出。

### 第 3 步：执行安装

无冲突时：

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src "<克隆目录>" --delete-src
```

有冲突且用户选择了覆盖或跳过时，用对应参数重跑：

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src "<克隆目录>" --on-conflict skip --delete-src
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src "<克隆目录>" --on-conflict force --delete-src
```

用户要求两个版本都保留时，先在源目录把冲突的那个 skill 目录改名为 `<name>-repo`，并把其 SKILL.md 里 frontmatter 的 `name` 同步改成 `<name>-repo`，再重跑：

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src "<克隆目录>" --on-conflict skip
```

不要在 frontmatter 的 `name` 与目录名不一致的状态下直接安装，官方要求两者相同，不一致的 skill 可能不加载。

### 第 4 步：生效与汇报

安装完提示用户执行 `/reload-skills`，或重启会话。汇报时按 file-change-report 的格式列出：装了哪些目录、删了哪个克隆目录、跳过了哪些。

## 参数速查

| 参数 | 作用 |
|------|------|
| `--src` | 必填，克隆下来的大文件夹 |
| `--dry-run` | 只打印计划，不写盘 |
| `--on-conflict` | `ask`（默认）/ `force` / `skip` |
| `--delete-src` | 全部成功后删除克隆目录 |
| `--keep-nested` | 把嵌套子 skill 也单独安装 |

## 安全边界

- 脚本拒绝删除：盘符根目录、用户主目录、skills 目录本身及其上级、包含 skills 目录的路径。
- 脚本忽略 `.git`、`node_modules`、`__pycache__`、虚拟环境等目录，拷贝时不带过去。
- 嵌套的 `SKILL.md`（例如 `artifact/SKILL.md`）默认不装，避免 split 出无意义的子 skill；需要时显式加 `--keep-nested`。

## 卸载

反向操作就是删掉 `~/.claude/skills/<name>` 整个目录，然后 `/reload-skills`。删除前必须确认目录名与要卸载的 skill 一致，不要按前缀批量删。
