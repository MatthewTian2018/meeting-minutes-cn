# 中文会议纪要与复盘

将中文会议逐字稿、手写笔记或议程整理成两份独立文件。正式纪要记录议题、决定和下一步计划。内部复盘单独列出不同意见、行动项缺口、评分及依据，请在分发前核对文件和收件人。

## 使用方法

在 Claude 中启用插件，附上有权处理的会议材料并说明需求。例如：

- 把这次会议的逐字稿和笔记整理成纪要和复盘。
- 只要纪要，先给我看稿。
- 根据逐字稿列出下一步计划，缺少责任人或时限的地方写“待明确”。

可用 [虚构逐字稿](skills/meeting-minutes-cn/examples/fictional-transcript.txt) 和 [虚构笔记](skills/meeting-minutes-cn/examples/fictional-notes.txt) 试用。示例 Word 文件可从 [v2.0.0 发布页](https://github.com/MatthewTian2018/meeting-minutes-cn/releases/tag/v2.0.0) 的 Claude 技能包获取。

## 运行条件

脚本在宿主提供的执行环境中运行。生成 Word 需要 Python 3.10 或以上及 python-docx 1.2.0。正式纪要还需方正小标宋简体、黑体、楷体_GB2312、仿宋_GB2312、宋体。插件不附带字体。执行环境不具备所需条件时，可先取得结构化 JSON 和摘要。手写笔记识读需要支持图像输入的模型。

## 隐私与许可

插件脚本不主动联网或上传会议材料。使用前请确认宿主的数据处理政策适合该会议。发布前请人工复核内容和排版。详见 [隐私说明](PRIVACY.md)、[使用条款](TERMS.md) 和 [Apache-2.0 许可证](LICENSE)。

[源码与问题反馈](https://github.com/MatthewTian2018/meeting-minutes-cn/issues)
