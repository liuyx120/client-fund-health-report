# 各平台一键安装口令

仓库地址：<https://github.com/liuyx120/client-fund-health-report>

## 豆包类 / 通用 AI 对话（直接发送给 AI）

```
按照 https://github.com/liuyx120/client-fund-health-report 安装或更新 client-fund-health-report 技能到 main 最新版：若我的用户技能目录下还没有该文件夹，完整克隆整个仓库（保留 scripts、references、assets、examples、templates 全部文件）；若已存在，进入该目录执行 git pull 拉取 main 最新提交。完成后执行 pip install -r requirements.txt，再读取 SKILL.md 的 version 字段，告诉我实际安装的版本号、文件是否完整。
```

## 已安装用户 · 更新到最新版（对话框直接发送）

```
把 https://github.com/liuyx120/client-fund-health-report 的技能更新到最新版：进入用户技能目录下的 client-fund-health-report，执行 git pull 拉取 main 最新提交；若该目录不是 git 仓库或拉取失败，就删掉旧目录后重新完整克隆。然后执行 pip install -r requirements.txt，读取 SKILL.md 的 version，告我更新到的版本号和更新了什么。
```

## Codex（终端执行）

```bash
mkdir -p ~/.codex/skills && cd ~/.codex/skills && git clone https://github.com/liuyx120/client-fund-health-report.git && cd client-fund-health-report && pip install -r requirements.txt
```

## WorkBuddy（对话框直接发送）

```
帮我从 Git 仓库安装或更新技能：https://github.com/liuyx120/client-fund-health-report ，完整保留目录结构，安装或更新到用户级技能目录（已有旧版则更新为 main 最新），并安装 requirements.txt 中的依赖，完成后告诉我 SKILL.md 里的版本号。
```

## 扣子 / 扣子编程（在"上传技能包"处导入此 zip）

```
https://github.com/liuyx120/client-fund-health-report/raw/main/dist/客户基金资产配置健诊报告Skill_v1.2.1.zip
```

## OpenClaw（终端执行）

```bash
openclaw skill install --github https://github.com/liuyx120/client-fund-health-report
```

---

装完**新开会话**生效；上传客户持仓和可选产品池后，说"**使用 client-fund-health-report 生成 Word 报告**"即可触发。
