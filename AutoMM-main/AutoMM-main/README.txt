AutoMM 通用论文 Agent
=====================

AutoMM 根据你投递的选题、参考资料和模板生成论文。它会依次整理资料、
撰写正文、独立审阅，并在发现可修复问题时自动修订一轮。证据不足的内容
会标为待补，供后续核查。

一、投递格式

1. INBOX_TOPIC（选题，必需）
   每篇放 1 个 UTF-8 文件，只收 .md 或 .txt。
   建议写明论文题目或研究问题、文章类型、语言、篇幅和引用格式。
   示例文件名：选题.md 或 选题.txt。

2. INBOX_REFERENCES（参考资料，可选）
   每篇可放多个文件。队列不会按扩展名拒收参考资料，建议优先使用：
   - 文献原文：.pdf、.docx。系统会自动抽取正文。
   - DOI、链接清单、参考文献列表或研究笔记：.md、.txt。
   - 数据和已有实验结果：.csv、.tsv。关键变量和口径建议用 .md 说明。
   - 正文插图：.png、.jpg、.jpeg、.gif。
   扫描版 PDF 请先做 OCR。其他附件可以随任务投递，能否读取取决于
   模型后端和可用工具。关键材料建议同时提供可读的文本版本。

3. INBOX_TEMPLATE（论文模板，必需）
   每篇直接放一份模板，文件名随意。支持 .docx、.pdf、.txt、.md、.tex。
   有现成的 Word 或文字可选中的 PDF，直接放原件。
   手上没有现成模板时，新建 论文结构.txt，按顺序列出章节即可。
   例如：摘要、引言、研究方法、结果、讨论、参考文献。


二、文件怎么放

只做一篇时，文件可直接放入各自的投递夹。多篇同时投递时，在三个投递夹
内使用同名子文件夹，系统按文件夹名配对。例如：

    INBOX_TOPIC\城市交通\选题.md
    INBOX_REFERENCES\城市交通\研究综述.pdf
    INBOX_REFERENCES\城市交通\观测数据.csv
    INBOX_TEMPLATE\城市交通\期刊模板.docx

建议先放参考资料，再放选题和模板。选题与模板齐全后才会开始处理。
补交资料或修改输入会生成新版本，原有结果可以继续查看。

三、启动和查看结果

双击 start_papers.cmd 开始监听，按 Ctrl+C 停止。在 PowerShell 中也可运行：

    .\start_papers.cmd --dry-run    检查投递与配对
    .\start_papers.cmd --once       处理当前任务后退出

结果保存在 paper_work。每篇包含：

    paper.docx     Word 论文
    paper.md       Markdown 论文
    evidence.md    资料来源和证据记录
    review.md      审阅结果及待补事项
    status.json    交付和审阅状态
