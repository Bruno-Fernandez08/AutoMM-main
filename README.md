# AutoMM 通用论文 Agent

AutoMM 从三个投递夹组装论文任务，自动完成资料整理、正文撰写、独立审阅和必要的修订。

| 投递夹 | 内容 |
|---|---|
| [INBOX_TOPIC](INBOX_TOPIC/README.md) | 一份 UTF-8 的 .md 或 .txt，写明研究问题、语言和篇幅等。 |
| [INBOX_REFERENCES](INBOX_REFERENCES/README.md) | 可选。文献用 .pdf 或 .docx，DOI 清单和笔记用 .md 或 .txt，数据推荐 .csv 或 .tsv，插图支持 .png、.jpg、.jpeg、.gif。 |
| [INBOX_TEMPLATE](INBOX_TEMPLATE/README.md) | 直接放一份模板，文件名随意。支持 .docx、.pdf、.txt、.md、.tex。 |

模板可以用现成的 Word 或文字可选中的 PDF。手上没有现成模板时，用一个 .txt 文件按顺序列出所需章节即可。

只做一篇可以直接平铺文件。多篇论文在三个投递夹中建立同名任务子目录，例如各建一个「城市交通」目录。选题和模板齐全才启动。建议先投参考文献，再放选题和模板。补充材料后会生成新版本。

双击 start_automm.cmd 持续监听，按 Ctrl+C 停止。在 PowerShell 中运行 .\start_automm.cmd --dry-run 可检查配对；运行 .\start_automm.cmd --once 可处理一轮后退出。

交付目录为 paper_results/<任务>-<内容指纹>/，包含 Word、Markdown、证据和审阅记录。先看 status.json 和 review.md。运行日志及输入快照在 .paper_work/。模型后端和超时在 config/agent_runtime.yaml 配置，默认使用 DeepSeek Harness CLI。
