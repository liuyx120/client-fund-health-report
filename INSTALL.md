# 各平台安装与更新口令

仓库地址：<https://github.com/liuyx120/client-fund-health-report>

## 一、首次安装口令

### 豆包类 / 通用 AI 对话（直接发送给 AI）

```
按照 https://github.com/liuyx120/client-fund-health-report 安装 client-fund-health-report 技能：完整克隆整个仓库到我的用户技能目录（保留 scripts、references、assets、examples、templates 全部文件），再执行 pip install -r requirements.txt，装好后告诉我 SKILL.md 里的版本号。
```

### Codex（终端执行）

```bash
mkdir -p ~/.codex/skills && cd ~/.codex/skills && git clone https://github.com/liuyx120/client-fund-health-report.git && cd client-fund-health-report && pip install -r requirements.txt
```

### WorkBuddy（对话框直接发送）

```
帮我从 Git 仓库安装技能：https://github.com/liuyx120/client-fund-health-report ，完整保留目录结构，安装到用户级技能目录，并安装 requirements.txt 中的依赖，完成后告诉我 SKILL.md 里的版本号。
```

### 扣子 / 扣子编程（在"上传技能包"处导入此 zip）

```
https://github.com/liuyx120/client-fund-health-report/raw/main/dist/客户基金资产配置健诊报告Skill_v1.2.1.zip
```

### OpenClaw（终端执行）

```bash
openclaw skill install --github https://github.com/liuyx120/client-fund-health-report
```

## 二、已安装用户更新口令

### 豆包类 / 通用 AI 对话（直接发送给 AI）

```
把 https://github.com/liuyx120/client-fund-health-report 的技能更新到最新版：进入我的用户技能目录下的 client-fund-health-report，先执行 git pull 拉取 main 最新提交；如果该目录不是 git 仓库或拉取失败，就把它删掉，再完整克隆仓库到该位置，最后执行 pip install -r requirements.txt，告我 SKILL.md 里的版本号，并提醒我新开会话生效。
```

### Codex / 本地已克隆目录（终端执行）

```bash
cd ~/.codex/skills/client-fund-health-report && git pull && pip install -r requirements.txt
```

目录不是 git 仓库时，删掉后重新按“一、首次安装口令”装一次。

### 扣子 / 扣子编程（zip 安装的）

在"上传技能包"处重新导入最新 zip，覆盖旧版本：

```
https://github.com/liuyx120/client-fund-health-report/raw/main/dist/客户基金资产配置健诊报告Skill_v1.2.1.zip
```

---

装完或更新完**新开会话**生效；上传客户持仓和可选产品池后，说"**使用 client-fund-health-report 生成 Word 报告**"即可触发。
