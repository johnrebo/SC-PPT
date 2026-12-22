# SC-PPT

为中文竞赛答辩、工程项目展示和专家汇报整理的两套 Codex 技能。可以从项目材料组织一场限时答辩，也可以只换原稿中的一张图，保留别处的文字、圈注和版式。

[下载完整仓库](https://github.com/johnrebo/SC-PPT/archive/refs/heads/main.zip) · [查看可编辑样稿](examples/changeover.pptx) · [查看模拟数据](examples/changeover.csv) · [逐页工作表](skills/sc-ppt-skill/assets/plan.csv)

![产线换型答辩示例，分组柱状图比较四道工序调整前后的停机时间](examples/changeover.png)

## 先选一个入口

| 你要做的事 | 使用哪个技能 | 需要准备什么 |
| --- | --- | --- |
| 按页改稿、梳理答辩逻辑、核对图表、准备讲稿和追问 | [SC-PPT 基础版](skills/sc-ppt-skill/SKILL.md) | 只需基础版。实际生成、渲染或修改文件时需要相应的演示文稿工具。 |
| 用 PPT Master 从资料生成整套新稿、填充模板、重建参考页或重排视觉 | [SC-PPT Master 融合版](skills/sc-ppt-master/SKILL.md) | 安装两套 SC 技能，另按 [PPT Master 官方说明](https://github.com/hugohe3/ppt-master) 配置引擎。 |

自由设计时，SC-PPT 偏好白底、深色标题、蓝色分组和少量红色强调。已有模板、指定版本和本次修改要求优先。工作流会区分项目实测、原型演示与未来计划，还会检查哪些对象能在 PowerPoint 中单独编辑。

## 安装

下载并解压仓库，或运行下面的命令。

```sh
git clone https://github.com/johnrebo/SC-PPT.git
cd SC-PPT
```

将 `skills/` 下需要的完整子目录放到你的技能目录中，例如 `$CODEX_HOME/skills/` 或 `~/.codex/skills/`。目录结构应为 `skills/sc-ppt-skill/SKILL.md`，旁边保留 `agents/`、`assets/`、`references/` 和 `scripts/`。原先装过同名技能时，先保留个人修改和项目资料，再合并更新。开启新会话后直接点名技能。

## 可以直接试的三个请求

**限时答辩**

> $sc-ppt-skill 根据附件中的项目报告设计 5 分钟答辩。先给逐页标题、用到的图表、证据位置、预计用时和评委可能追问的问题。标明还没有现场验证的结论。

**只改指定页**

> $sc-ppt-skill 使用我标明的终稿，只替换第 6 页右侧的设备照片。保留红色圈注、图注和其余页面，另存为新版。比较原稿和新版，解释需要人工复查的差异。

**按模板出稿**

> $sc-ppt-master 按提供的答辩模板制作可编辑 PPTX。保留母版，使用实验表里的数据生成可编辑图表，把计算依据写进演讲者备注。标出无法拆分的图像区域。

## 用示例核对数字和编辑性

[三页工程答辩样稿](examples/changeover.pptx)包含约 75 秒的讲稿、原生柱状图、嵌入式数据表和原生 PowerPoint 表格。所有数字均为教学模拟值。

1. 对照 [CSV](examples/changeover.csv)，原流程共 25 分钟，调整后共 17 分钟。停机时间降幅为 8 ÷ 25 = 32%。备料和校准两项合计节省 7 分钟，其余 1 分钟来自拆装。
2. 在 PowerPoint 的第 2 页选择图表，查看“编辑数据”。第 3 页可直接修改表格单元格。修改数据后应同步更新标题、正文和备注中的数字。
3. 试着追问“能否据此说人工成本降低了 32%？”第 3 页与备注说明还需核算停机前备料所用的工时。

## 检查局部改稿

在仓库根目录运行。检查器只使用 Python 3.10+ 标准库，不联网，也不修改演示文稿。

```sh
python skills/sc-ppt-skill/scripts/check_pptx.py examples/changeover.pptx
python skills/sc-ppt-skill/scripts/check_pptx.py 新版.pptx --original 原稿.pptx --allow 2,5-7
python -m unittest discover -s tests -v
```

比较结果区分提取内容的变化和其他文件差异。PowerPoint 另存时可能重写未改页面，因此范围外提示需要对照渲染图判断。检查器不验证视觉效果、放映或脱敏是否完整。详见[参数与退出码](skills/sc-ppt-skill/references/revision.md)。

## 制作指南与来源

- [竞赛页型与版式](skills/sc-ppt-skill/references/competition-presentation.md)涵盖背景、方案、硬件、链路、验证和落地。
- [答辩与证据](skills/sc-ppt-skill/references/defense.md)给出控时、口径核查和备答示例。
- [局部修改与放映](skills/sc-ppt-skill/references/revision.md)涵盖范围核对、动效演示、PDF 静态画面与公开副本检查。

SC-PPT 源自个人使用的中文答辩与改稿习惯。新版参考了 [Mary PPT Studio](https://github.com/aalandbartelt-cyber/mary-ppt-studio/tree/d9097eeff6284dc7eb88d9f0fa37aadca97af826) 对证据、口播和放映复核的组织思路。融合版衔接 Hugo He 的 [PPT Master](https://github.com/hugohe3/ppt-master)。这两个项目的代码、样稿与引擎均未打包，第三方项目各自的授权和安装方式见原仓库。
