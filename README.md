# skills

Claude Code 个人 skill 合集，所有 skill 平铺在仓库根目录，每个目录是一个独立 skill。

## 安装方法

Claude Code 只扫描一级目录，要求结构是 `~/.claude/skills/<skill名>/SKILL.md`，不递归往下找。所以**不能把整个仓库文件夹直接放进 skills 目录**，必须先把里面的 skill 逐个拎出来。本仓库自带安装器 `skill-repo-install`，专门做这件事。

### 第一步：把安装器拷到本地

安装器必须先存在于本地，才能用它拆仓库。新机器上第一次使用时，手动复制一次：

```bash
mkdir -p ~/.claude/skills
cp -r <仓库路径>/skill-repo-install ~/.claude/skills/
```

Windows 下在 Git Bash 里执行同样的命令即可。复制完重开 Claude Code 会话，安装器才会被加载。

### 第二步：在克隆目录外运行安装器

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src <仓库路径> --dry-run
```

`--dry-run` 只打印计划，不写任何文件。确认列表无误后，去掉它正式安装：

```bash
python -I ~/.claude/skills/skill-repo-install/scripts/install_skills.py --src <仓库路径>
```

安装器会扫描仓库下所有 `SKILL.md`，跳过 `.git`、`node_modules`、`__pycache__`、虚拟环境等目录，按每个 SKILL.md 里 frontmatter 的 `name` 建目录，复制到 `~/.claude/skills/`。

### 第三步：让 skill 生效

在 Claude Code 里执行 `/reload-skills`，或者重启会话。

## 常用参数

| 参数 | 作用 |
|------|------|
| `--src` | 必填，仓库所在目录 |
| `--dry-run` | 只打印计划，不写盘 |
| `--on-conflict ask` | 默认，遇到同名 skill 时停止并列清单，等待选择 |
| `--on-conflict force` | 同名时覆盖本地版本 |
| `--on-conflict skip` | 同名时保留本地版本 |
| `--delete-src` | 全部安装成功后删除仓库目录 |
| `--keep-nested` | 把嵌套在其他 skill 内的子 skill 也单独安装 |

## 同名冲突怎么处理

`ask` 模式下脚本会以退出码 2 结束，并打印冲突的 skill 名单。此时有三种做法：用 `--on-conflict force` 覆盖本地，用 `--on-conflict skip` 保留本地，或者先把仓库里那个 skill 目录改名并把其 SKILL.md 里的 `name` 同步改掉，再安装以并存两个版本。

## 注意事项

1. 不要在克隆目录内部直接运行仓库里那份安装器副本。脚本本身在 `--src` 里时，`--delete-src` 可能删掉正在执行的目录。统一跑 `~/.claude/skills/` 下那份。
2. `memo-reminder/daily.md` 是运行时会被改写的待办文件，本地版本才是有效数据，安装时不要用 `force` 覆盖它。
3. 更新 skill 的正确流程是重新 clone 或 pull 仓库，再跑一次安装器，不要手工逐个复制，容易漏掉脚本文件。
4. 安装器只负责用户级安装，目标固定为 `~/.claude/skills/`，不支持项目级 `.claude/skills/`。
