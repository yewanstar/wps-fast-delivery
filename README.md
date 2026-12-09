# WPS 文件处理流程

用本地脚本完成常见 Office 修改，再用 WPS 做原生验收。

保留原文件，验收副本与交付件一致；说明实际检查范围。

![用途与案例](examples/images/workflow.png)

## 看案例

[图片、文字说明和使用指令](examples/README.md)。每个例子说明其来源性质，真实产物预览和方法演示分别标注。

## 使用

将本仓库完整下载到当前 AI 工具支持的 Skill 目录，读取 [SKILL.md](SKILL.md)。Codex 常见目录为 `~/.codex/skills/wps-fast-delivery`；安装位置按自己的工具配置选择。

```text
请使用 $wps-fast-delivery，根据我提供的材料完成任务。
沿用我指定的范围和模板，输出新文件；缺少业务事实时不要编造。
```


附带的本地 OOXML 编辑脚本可独立运行；WPS 原生验收需要使用者自己的 WPS 和可用集成。本仓库不包含作者机器的桥接服务。详见[依赖](DEPENDENCIES.md)。

## 分享内容

核心流程见 [SKILL.md](SKILL.md)，环境适配和脱敏范围见 [PORTABILITY.md](PORTABILITY.md)。本仓库保留该 Skill 的特点，不携带客户合同、人员资料、企业品牌包或本机运行环境。
