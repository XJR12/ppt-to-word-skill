# PPT 转 Word · v1.0.0

将 PPT、PPTX 或整个课件目录整理成可继续编辑的 Word 阅读稿和 A4 打印稿。默认逐页保留原文、符号、顺序和重点，疑似错误另列。文字、原生表格、Office 公式尽量保持可编辑，图片、复杂叠层与旧公式保留原貌。支持样稿、断点续做、独立任务包和统一验收。

[下载独立安装 ZIP](https://github.com/XJR12/ppt-to-word-skill/releases/download/v1.0.0/ppt-to-word.zip) · [测试报告](TESTING.md) · [交接](ppt-to-word/references/handoff.md) · [整理规则](ppt-to-word/references/rules.md) · [验收](ppt-to-word/references/acceptance.md)

## 安装和第一份样稿

1. 解压独立 ZIP，把完整的 `ppt-to-word` 文件夹放到 Codex 的技能目录。设置过 `CODEX_HOME` 时用其下的 `skills`，否则用 `~/.codex/skills`。确认层级为 `skills/ppt-to-word/SKILL.md`。若下载仓库源码，只复制其中同名子目录，也可在仓库根目录执行 `python manage.py install`。
2. 新开会话，附课件或指定可访问路径。可直接试用安装目录下的 [三页自制样例](ppt-to-word/tests/example.pptx)。
3. 告诉助手本轮目标。例如“$ppt-to-word 请用自带样例先做第 1、3 页，工作放在当前目录的‘试做’，交到‘试做/outputs’，路径只用这次，给我样稿后停。”

批量示例：“$ppt-to-word 请把指定目录里的课件全部做完，由你统一验收。工作区用课件旁的‘排版工程’，成品放进它的 outputs，版式按附件。把目录偏好记在我指定的 Markdown 里。”

助手只问尚未确定的条件。默认递归处理指定目录全部课件。一个人可以全程完成，也可以只准备任务包、只执行或只验收。手动分享仅需独立任务目录。自动调度使用已有的可信 Python 适配器，按实际能力选择并发，无需特定模型、豆包或付费 API。

## 运行条件

- Python 3.10+，依赖见 [requirements.txt](ppt-to-word/scripts/requirements.txt)。运行 `python -X utf8 ppt-to-word/scripts/pipeline.py doctor` 检查当前环境，缺依赖时在选定环境用 `python -m pip install -r ppt-to-word/scripts/requirements.txt`。
- **新建任务包需要 Windows 桌面 PowerPoint 和 Windows PowerShell**。旧 PPT 优先原生转换，失败时请提供 PPTX 副本。Word 用于可选打印校样。无 Office 的执行者可以接收已导出的独立包。原生公式不要求额外库，LaTeX 转写另需 latex2mathml 和本机 Office 的 MML2OMML.XSL。
- 脚本负责提取、检查、排版和组装。执行者要对照图文填写答卷，不能直接批量确认初稿。打印版默认 A4、微软雅黑和 Arial、10.5 磅正文、单倍行距。白底母版需显式启用。每份最多 999 页，超出时先提供分段副本。
- 续做保留原件位置和项目目录。已有其他格式的课程工程用原工具继续，不覆盖、不迁移。共享目录的代号锁用于协调，实际身份与材料授权由主管确认。

## 维护

仓库根目录运行 `python manage.py export` 导出独立 ZIP，默认放在 dist/v1.0.0，已有文件不会覆盖。测试方法及限制见 [TESTING.md](TESTING.md)。项目使用 [MIT](LICENSE)，第三方依赖独立安装，详见 [依赖及许可](ppt-to-word/references/dependencies.md)。
