# SUBMISSION — 幻灯片生成与编辑 / Academic Presentation Generation and Editing

## 好任务

科研人员反复把同一份研究材料翻译成幻灯片：组会、开题、中期、答辩、评审。
难点不在复制段落，而在取舍与重排——哪条结果值得单独一页、图 3 和图 4 谁先
出现、一页放几个要点。现有 AI 工具的失败高度集中：整段塞满页面、关键数字
抄错或凭印象取整、图表位置放占位图或凭空生成的曲线、模板母版被覆盖、
改一页改坏后面所有页、导出后文字溢出/图片被裁、多轮迭代后说不清改了什么、
哪一版是交付版。本题要求把这个真实、高频、可检查的任务做成可运行的 Skill：
组织方用 3 个固定案例（真实母版/起始稿、固定受众/时长/页数）对比基础 Agent
与加载 Skill 的 Agent，以可编辑文件 + 页面预览检查结果。

## 好作品

`SKILL.md`（name: academic-slides-generation-editing）+ 真实可运行的
python-pptx 脚本库 `scripts/deckkit.py` 及五个 CLI。关键流程：

1. **输入发现**：先读 case.json/task.md 与真实材料（论文、数据、模板、
   起始稿），记录受众/时长/页数约束，不凭文件名猜内容。
2. **主张式大纲**（outline.json）：每页一个主张、主张即标题；要点是证据，
   每条带来源标注（§/Fig./Table）；图表分 redraw-from-data（仅当原始数据
   有表可依）与 cite-original（标注占位：插什么、源自哪）两类，绝不编造曲线；
   数据表逐格转录并注来源；每页带 evidence、讲稿、过渡、不确定性。
3. **生成可编辑 .pptx**：16:9 或模板尺寸；给模板时保留其母版/版式/尺寸、
   只在最空版式上放命名形状（claim-title/bullets/data-table/
   figure-placeholder/evidence-footer）；每页有证据页脚、页码，演讲备注含
   主张、叙事角色、讲稿、逐条证据映射。
4. **指令式编辑**（edit_deck.py）：set_title/set_bullets/replace_text/
   add_slide/delete_slide/move_slide/set_table/add_figure/set_evidence/
   set_notes 十类操作，全部限定到指名页、必须写理由、永不原地修改；
   replace_text 先数匹配数，0 个或多个（未显式 allow_multiple）一律拒绝；
   非结构编辑逐页哈希（XML+备注）证明未涉及页面字节不变；结构编辑用
   diff_deck.py 生成逐页变更清单（modified/added/removed/moved，含增删文本）。
5. **导出后回读校验**（verify_deck.py）：形状越界、文本溢出估算（含 CJK
   字宽）、主张标题、备注与证据页脚存在性、字号下限、字体清单、表格与
   大纲逐格一致；preview.py 生成 HTML 全文预览 + SVG 联系表供检查。
6. **result.json** 按 resources/result-schema.json：case_id、状态、交付物、
   逐页证据映射、校验结论、变更记录、不确定性与限制，诚实标注部分完成。

适用条件：给定论文/材料（可带模板或起始稿）生成或改编学术汇报。
不适用：文献综述本身、科研绘图算法、文字润色、PPT 软件开发。

## 好效果

与基础 Agent 的典型失败对照，本 Skill 的增益是可核验的机制而非自述：
主张式标题迫使每页可讲清；逐条来源标注让每个数字秒级可查；图表
redraw/cite 二分杜绝编造曲线；限定域编辑 + 未触页哈希证明 + 逐页 diff
让多轮迭代可审计、可回退；回读校验在交付前抓住溢出/越界/表格不一致。

自备样例实跑（examples/，虚构论文，明确标注为示例）：9 页大纲建页 →
6 类编辑操作（改标题、限定域替换、换数据表、增页、改证据页脚、追加备注）
→ 校验 PASS（0 issues）→ diff 列出 2 页 modified、1 页 added、1 页 moved、
1 页仅备注变更；另验证：单页改标题时其余 8 页哈希证明未变；全局歧义替换
（"PC-4" 匹配 5 处）被拒绝且不写文件；move+delete 后仍 PASS。
`python3 scripts/selftest.py` 一键复跑全部 9 项检查。提交包为纯文本
（.pptx 只在本地临时目录生成验证），示例预览为 .html/.svg。
