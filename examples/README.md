# 局部改稿的交付过程

方法演示，非客户部署证明。

![局部改稿的交付过程](images/workflow.png)

示例只修改标题并输出新文件：

```json
{"operations":[{"op":"replace_text","find":"旧标题","replace":"新标题"}]}
```

```sh
python3 scripts/office_edit.py input.docx output.docx plan.json
```

脚本只处理OOXML；WPS原生排版、计算和PDF导出由使用者的原生集成完成。图片表达流程，不冒充WPS运行截图。

## 如何复用

```text
请使用 $wps-fast-delivery，参考本例的组织方法处理我提供的材料。
使用我自己的项目事实、模板和输出目录；保留已经确认的范围。
```
