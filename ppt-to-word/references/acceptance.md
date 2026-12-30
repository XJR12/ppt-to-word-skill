# 主管验收

1. 全程由一个主管汇总。先看 status 和 `python pipeline.py audit "项目"`。对照 W（项目下 work/ppt-to-word）的 course.json、work/native、work/clean、jobs/编号/original、导出异常、answer.md 与 notes.md。核对包数、页序、所有对象去向、疑似笔误及看图限制。不要将未看图记录成已看。
2. 对照原页检查错序、缺句、上下标和正负号、单位、表格合并和底色、脚注、公式、隐蔽文本、标注及裁切。检查 skip 和重排理由。若需重做，用 [交接说明](handoff.md) 的本地重开或独立包返工步骤。审核外部文稿时直接对照原件，不初始化项目。只验收已有工程时按现状出报告，不接管执行。
3. 已提交部分可用 `python ppt.py "项目" draft 01`，或用 `python ppt.py "项目" build 01 001-012` 按包边界分段试排。章内图片可通过 `python ppt.py "项目" review 01` 在本机回环地址复核，分段稿须追加相同页段。保留原图优先，替换、删除需要授权。决定写在章节 review 目录，退出后重新组装。缺页或改动过的答卷不算正式交付。
4. 完整交付用 `python pipeline.py build "项目"`，自动核验 Word 并按章写入指定输出。单独复验用 `python pipeline.py verify "项目"`。查 W/work/audit.json 和 W/jobs/编号/review/复核.md，将真实疑点、原件已知错误与未核实内容单列成 Markdown 交给用户。无法辨认保留现场。不得仅凭校验成功宣称内容全部正确。
5. 有桌面 Word 时，用 `python proof.py "本批成品目录" "新的校样目录" --timeout 180` 导出。优先使用 PowerShell 7，回退 Windows PowerShell，整批超时秒数可调。超时先核查 Word 提示及后台自动化进程，不重复启动，也不要关闭用户的 Word 窗口。成品目录只放本批文件。目视检查 PDF 页宽、裁切、表格分页、公式和图片清晰度。缺 Word 时说明仅检查文档结构。记录实际检查过的页和仍需复核的位置。

可选细排文件位于 W/work，均为主管逐项核实后单独配置的 JSON。table-pictures.json 如 `{"01":{"B002-3":["P002-5"]}}` 将后续图片放入表末空行，至多两图。inline-pictures.json 如 `{"01":{"P003-8":"符号 ( )"}}` 对应手排原句与紧随其后的图片，图放在括号空白处。只能用实际存在的编号，不能覆盖原文字。复核表格图片及行内图时检查实际插入位置。

静态图不能展示完整动画。组合图、旧公式、复杂箭头、图中表格可能以图像保留。主题继承、链接、自动编号、字体替换、遮挡和读图准确性须人工确认。原始快照留在 W/jobs/编号/source.pptx，启用净化时未经净化的原生副本在 W/work/native。
