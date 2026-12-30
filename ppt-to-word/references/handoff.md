# 环境与交接

以下命令从 Skill 的 scripts 目录展示，实际执行时用脚本绝对路径和用户指定的项目、输出与文件路径。Python 3.10+，优先使用已验证的本机解释器。Windows 的 pipeline.cmd 和 ppt.cmd 可替代对应 Python 命令，使用 PPT_PYTHON 指定解释器绝对路径，未设置时尝试 py -3 和 python。

```text
python -B -X utf8 pipeline.py doctor
python -B -X utf8 pipeline.py prepare "项目" "课件目录" "另一份.pptx" --output "交付目录"
python -B -X utf8 pipeline.py status "项目"
python -B -X utf8 ppt.py "项目" status 01
```

- 缺依赖时告知用户，可在选定环境中用同一解释器执行 `python -m pip install -r requirements.txt`。新建包需要 Windows 桌面 PowerPoint 和可运行本地脚本的 Windows PowerShell。注册检测不保证 COM 可用。先检查桌面会话、信任与执行策略，禁止擅改策略。旧 PPT 由 PowerPoint 生成无宏 PPTX 工作副本；无法转换时索取 PPTX。在具备 Office 的机器建包后，可把获准的独立包交给其他系统填写。无渲染环境不要临时编造原页图。
- 原生 Office Math 无需 LaTeX。确认要转写且有条件核对时另装 latex2mathml。自动查找本机 Office 的 MML2OMML.XSL，必要时通过进程变量 MML2OMML_XSL 指定合法副本。缺少时保留原图并标疑点。Word 只用于可选打印复核。
- 给新项目指定独立目录，默认输出为项目下 outputs。多个目录递归自然排序，显式文件按输入次序，同一路径去重。排除锁文件、本项目工作区、执行包和输出。源目录不要混入其他工程副本。每文件一章，最多 999 页，按实际放映顺序均分，每包至多 12 页。
- 新建可选 `--layout 样式.json`，示例 `{"zh":"微软雅黑","en":"Arial","size":10.5,"spacing":1.0}`。仅授权后用 `--clean` 尝试白底，复杂背景回退并记入 work/clean。仅明确要求重点前移时才用 `--focus`，本地答卷相关页标记 `@001 focus`。独立包保持原序。
- 经授权把项目与输出的**父目录**、版式和适用范围写入用户指定 Markdown，续用时从该文件读取并为新项目选择独立子目录，避免重用旧工程。默认只保存本项目正常续做所需的 project.json 和 course.json。
- 以下 W 指项目下 `work/ppt-to-word`。续做时先看 status、W/course.json、现有答卷、占用、回执和疑点。运行 `pipeline.py prepare "项目"` 仅补建未完成章节，已索引章核验后跳过。若同时提供来源，必须与冻结清单相符。未确认的半成品保留待检查。旧格式请继续用旧入口。

## 同机共享工作区

主管给执行者完整包号、独立短代号和终点。示例包号以 status 为准。只编辑自己领取的 W/jobs/01/packs/001-003 内 answer.md、notes.md。读 input.md、overview.jpg、对应 original 和 assets，按 [规则](rules.md) 整理。只有实际核对后才把页标记 ? 改为 @。notes.md 必填是否看图和具体疑点，无疑点明示。包锁协调协作，不能鉴别身份。

```text
python ppt.py "项目" claim 01/001-003 A
python ppt.py "项目" check 01/001-003
python ppt.py "项目" preview 01/001-003 A
python ppt.py "项目" submit 01/001-003 A
```

- claim 只给章号时领取一个空闲包或返回本人仍在做的包。查看输出确认领取成功。copy 可生成私有只读参考副本，release 释放并保留答案。已交本地包只有主管核实后用 `reopen 01/001-003 A` 重开，再交由原代号修订提交。
- 样稿在包外写独立答卷，仅含指定页及其全部对象，例 `python ppt.py "项目" sample 01 1,3 "样稿.md"`。输出到 W/samples，不改变正式答卷。程序建索引需要读取所选文件的全部页，仅整理样稿页。
- 换人时可照发“请在指定项目用代号 A 领取 01/001-003，逐页看图，按 rules.md 整理并提交，返回疑点后停。”只交独立包时用下节说明。

## 独立包与已配置调度器

```text
python pipeline.py stage "项目" --only 01/001-003 --worker Alex
python pipeline.py collect "项目" --only 01/001-003
python pipeline.py repair "项目" --only 01/001-003 --reason "第 3 页核对图注" --worker Alex
python pipeline.py run "项目" --runner "适配器.py" --parallel 2 --count 2
```

- stage 预占并生成项目下 workers/ppt-to-word 中的独立目录。只交该目录，旁边的回执留给主管。可分次指定不同人员。让对方读 task.txt 和 input，只返回 output/answer.md 和 output/notes.md，后者首行原样写交接号，之后写疑点。主管放回对应 output 后显式 collect。不要拿另一台机器的工作区覆盖主管工程。
- 自动执行用可信的、已配置的本地 Python 适配器，参数为单个任务目录绝对路径，工作目录为该目录。同步等待本次工作完成，写齐上述两文件再以 0 退出。失败用非零，不能静默重试。外部执行器把凭据和会话记录留在自身配置中。豆包 Work 可由适配器接入，不内置模型或登录。按授权、可用会话数和资源选择并发，默认串行，可用 --only 限包。遇读图额度提示降低后续并发并安排主管补看。测试适配器只验证合成样例，不处理实际材料。
- status 显示 ready 待人工返回、running 执行中、unknown 未确认、returned 待收回、collected 已收、stopped 已停止。不要重复派发。控制器异常时先核对原进程和对方结果，确认已结束才执行 `pipeline.py resolve "项目" --only 01/001-003 --confirmed returned --reason "已核实两份文件并确认进程退出"` 再 collect。无有效返回则确认 stopped，再 repair。返工新建目录和交接号，保留旧稿，自动返工需另给 --runner。交接号和摘要只防混包与误改，主管仍需逐项核实。
