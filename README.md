# 中国海关数据分析 · 外贸选市场 v2.2

拿到中国海关导出的 CSV，先看哪个市场买得多，再看增长靠的是数量还是每单位金额。生成的 Excel 保留每个贸易伙伴的明细，方便回到原表核查。

**可以直接用 Python 跑，也可以交给支持 Skill 的 AI 助手。** 两个脚本在本地读取 CSV 和 JSON。是否把数据交给 AI 助手，由你决定。发布包只附合成样本。

## 30 秒跑通一份示例

在解压后的 `china-customs-market-analysis` 文件夹打开终端。需要 Python 3.9 或更高版本。首次安装依赖的时间取决于网络。推荐用 `-o` 直接写出 UTF-8 文件，Windows PowerShell 与 macOS 终端的参数一致，可避免 `>` 重定向产生编码差异。不带 `-o` 时仍输出到标准输出。

### macOS / Linux（终端 bash / zsh）

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
python -B scripts/analyze_customs.py --monthly examples/sample_monthly_2025_2026.csv -o sample_analysis.json
python -B scripts/write_report.py sample_analysis.json examples/sample_brief.json 示例报告.xlsx
```

### Windows（PowerShell）

如果第一行提示找不到 `python`，改用 `py -3 -m venv .venv`。后面直接调用虚拟环境里的 Python，无需激活或修改执行策略。

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python -B scripts/analyze_customs.py --monthly examples/sample_monthly_2025_2026.csv -o sample_analysis.json
.\.venv\Scripts\python -B scripts/write_report.py sample_analysis.json examples/sample_brief.json 示例报告.xlsx
```

运行成功后，在当前文件夹打开 **示例报告.xlsx**。试着核对两处数字。样例中，2026 年 1–9 月对澳大利亚出口 **21,600 美元**，在三个市场中排第一。三个季度各自比上年同期增加 **10%、20%、30%**。同一个月的广东、山东两条记录虽然金额相同，仍要相加。样本仅供演示，不代表真实行情。

## 海关网怎么导表

**没表也可以直接说产品名。** 如果你的 AI 助手能控制可视化浏览器（如 Codex 桌面端、Antigravity），直接说「我想查不锈钢保温杯出口」，助手会先按官方税则查 8 位海关编码和品名，再帮你填好查询页。弹出滑块时，你在当前窗口手动滑一下，回「继续」，助手会接着核对、下载，收齐原表后生成六页 Excel。只有命令行时，助手会发编码和 5 行勾选清单，你下载后把 CSV 一起拖给它就行。

无论 AI 从海关统计平台代导，还是给无表学员开导表清单，都**必须导齐 4 份分月原表**，覆盖前 3 个完整年度（每年 1–12 月）+ 当年已发布月份。**严禁 AI 为减少滑块验证次数而主动建议、引导或擅自只导 1–2 年。**

以 2026 年为例，先导 2026 年 1 月至最新已发布月，再分别导 2025、2024、2023 年全年。少一个完整年度就看不全近三年的大方向，缺当年数据又可能漏掉最新季度。四份齐全才能同时核对三年走势和最近三个完整季度的同比、环比及提速。

只有学员自己已下载部分旧表，且明确表示不再去海关网补导，才允许按现有旧表降级分析并注明缺口，写清实际覆盖期、缺失年月和无法比较的指标。本次代导或按清单下载的表没收齐时，列出待补年月，补齐后再算。

**遇到滑块拼图、图形验证码、扫码验证、其他人工验证或浏览器安全证书警告，AI 必须立刻停手。** 严禁 AI 尝试自动拖拽、点击、计算或识别验证内容，严禁自动点击通过证书警告，严禁刷新绕过或用任何脚本、接口跳过验证或证书警告。保持当前可见浏览器窗口停在原页，不关闭、不最小化、不遮挡。通知真人用户手动完成验证或确认页面安全。只有等用户回复「继续」或「好了」，才能回到原页核对。仍有拦截就继续停手，确认已放行且结果无误后再接力点击导出。

助手只能用你看得见的窗口。页面打不开或出现证书警告时，请先核实官方入口，安全打开后再回复。详见[海关网导表与人工验证流程](references/customs-portal-export.md)。

从[海关政务服务「我要查」](https://online.customs.gov.cn/mySearch/)进入「海关统计数据查询」，或打开[海关统计数据在线查询平台](http://stats.customs.gov.cn/)。下面以寻找钓鱼竿出口市场为例，页面名称如有调整，以实际界面为准。

```text
选择方向与币种  →  填商品编码  →  选时间并勾分月  →  选输出分组  →  查询并导出 CSV
  出口、美元        95071000        每次查一年          商品、贸易伙伴
```

| 设置 | 怎么选 | 为什么 |
| --- | --- | --- |
| 进出口、币制 | 选「出口」，各次都用美元或都用人民币 | 进口和出口要分开算，两种币值不能直接相加 |
| 商品 | 填本次要查的 8 位商品编码，保留开头的 0 | 不同编码分别出榜，一个编码也可能含多种规格 |
| 贸易伙伴 | 想找市场时，范围选全部 | 只查一个国家，就只能看这个国家 |
| 时间 | 勾选「分月展示」，当年查到最新已发布月，前三个完整年度逐年重设为 1–12 月 | 切到去年时，截止月可能还停在今年的月份 |
| 输出分组 | 全球排名只勾「商品」「贸易伙伴」，不勾「注册地」「贸易方式」 | 加分组会增加行数，可能导不全 |
| 导出 | 点「导出数据」→「确定」，每下载一份就核对表头、编码、起止月份和条数，复制并改名后再查下一年 | 默认文件名相似，可改成 `中国海关出口原表_2025年01-12月_95071000.csv` |

**页面或 CSV 达到 10,000 条**，即使刚好一万也要拆成半年或按季重查。只用核对完整的分段，不能拿截断表算排名。

想看国内货源省份，另查当年，取消分月，只勾「商品 + 注册地」。这份附表不能替代四份分月原表。它缺贸易伙伴列，单独看，别和国家明细一起算。注册地可以帮助找供应商，工厂地址还要核实。

## 换成自己的原表

上面的两年合成样本仅用于试跑。换成实际文件时，每个路径单独加引号，按原表类型选择命令。macOS / Linux 在刚才激活的环境里运行，Windows 把下列各行开头的 `python` 换成 `.\.venv\Scripts\python`。

**有「数据年月」列**时，加上 `--monthly` 把每月汇总带到 Excel。

```sh
python -B scripts/analyze_customs.py --monthly "出口2023.csv" "出口2024.csv" "出口2025.csv" "出口2026.csv" -o analysis.json
```

**已有旧表没有「数据年月」列**时，脚本可识别「24年全年」「26年第一季度」「26年1-8月份」等文件名。下面演示的是学员明确不再补导时怎样读取旧表。时间看不出来，核实原查询范围后用 `--period` 指定即可。

```sh
python -B scripts/analyze_customs.py "24年全年.csv" "数据导出.csv" "26年1-8月份.csv" --period "数据导出.csv=2025" -o analysis.json
```

- 各区间要分开。已用 1–8 月合计时，不要再放入同一年的第一季度。年度总额无法拆成四个季度。
- 同时有美元和人民币列时默认用美元，可加 `--currency CNY` 选人民币。单查某国可加 `--market 法国`。
- 凑齐最近三个连续单季，可按三季合计比较体量。缺少去年同季时，仍可看各季金额和能计算的环比。只有年表或区间表时，按最新一期看体量，有可比上年再看年度增长。

**生成报告**前，复制并修改 [sample_brief.json](examples/sample_brief.json)，另存为 UTF-8 编码的 `brief.json`。把示例产品、方向、贸易伙伴范围、编码、结论和核查动作换成实际内容。候选市场最多三个，可以填榜外国家。没有核实到政府、海关或监管机构原文时，保留空的 `sources` 数组。完整字段说明见 [SKILL.md](SKILL.md)。

```sh
python -B scripts/write_report.py analysis.json brief.json 市场分析.xlsx
```

重复执行会更新同名工作簿。想保留旧版，请换个输出文件名。

## 六张表怎么读

| 工作表 | 先看什么 |
| --- | --- |
| 先看这里 | 看时间、方向、预警和下一步要核实的市场 |
| 国家排名 | 看体量榜，再看增长或提速时实际多卖了多少钱 |
| 各国明细 | 找榜外国家，区分当期零出货、缺月和上年金额为零 |
| 趋势明细 | 同比跟去年同一段比，环比跟上一季比 |
| 市场解读 | 比较金额、数量和每单位金额，拿同规格产品去问价 |
| 月度与来源 | 回查月度或分期汇总、数量单位和政策原文 |

例如，同一编码去年出口 100 副、1,000 美元，今年出口 120 副、1,080 美元。总额涨了 8%，每副平均金额却从 10 美元降到 9 美元。可能是便宜规格卖得更多。要确认利润，还得拿同款的采购价、运费和买家报价一起算。

## 装到 AI 助手里

装好后，有表直接上传，没表直接报产品名。能控制可见浏览器的助手会按[导表流程](references/customs-portal-export.md)代填，在需要你验证时停下来。下面的安装命令会一起复制这份说明。

可跳过这一步，直接用上面的脚本。想让 AI 助手代跑，在**发布包内能看到 `SKILL.md` 的目录**打开终端，选下表对应的一行命令安装到当前用户。每个目录下会新建 `china-customs-market-analysis`。如果目标已存在，命令会直接停止，避免覆盖旧版。工具名链接到对应的技能目录说明。

### macOS / Linux（bash / zsh）一行安装命令

**Codex Desktop / CLI** 用户可直接用表中的命令安装到 `~/.codex/skills/`。如果本机的 Codex 使用 `~/.agents/skills/`，把命令中的 `$HOME/.codex/skills/` 换成 `$HOME/.agents/skills/` 即可。两个目录选一个安装。

| 工具 | 用户目录 | 一行安装命令（bash / zsh） |
| --- | --- | --- |
| [Codex](https://developers.openai.com/codex/skills/) | `~/.codex/skills/` 或 `~/.agents/skills/` | `d="$HOME/.codex/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |
| [Antigravity](https://antigravity.google/docs/skills/) | `~/.gemini/config/skills/` | `d="$HOME/.gemini/config/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |
| [Cursor](https://cursor.com/docs/context/skills) | `~/.cursor/skills/` | `d="$HOME/.cursor/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |
| [Claude Code](https://code.claude.com/docs/en/skills) | `~/.claude/skills/` | `d="$HOME/.claude/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |
| [OpenCode](https://opencode.ai/docs/skills/) | `~/.config/opencode/skills/` | `d="$HOME/.config/opencode/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |
| [Gemini CLI](https://geminicli.com/docs/cli/skills/) | `~/.gemini/skills/` | `d="$HOME/.gemini/skills/china-customs-market-analysis" && test ! -e "$d" && mkdir -p "$d" && cp -R SKILL.md requirements.txt scripts references examples README.md LICENSE "$d/"` |

### Windows（PowerShell）一行安装命令

如果 Codex 使用 `.agents\skills`，把命令中的 `$HOME\.codex\skills` 换成 `$HOME\.agents\skills` 即可。两个目录选一个安装。

| 工具 | 一行安装命令（PowerShell） |
| --- | --- |
| Codex | `$d="$HOME\.codex\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |
| Antigravity | `$d="$HOME\.gemini\config\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |
| Cursor | `$d="$HOME\.cursor\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |
| Claude Code | `$d="$HOME\.claude\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |
| OpenCode | `$d="$HOME\.config\opencode\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |
| Gemini CLI | `$d="$HOME\.gemini\skills\china-customs-market-analysis"; if (Test-Path $d) { throw "目录已存在：$d" }; New-Item -ItemType Directory -Force $d \| Out-Null; Copy-Item -Recurse SKILL.md,requirements.txt,scripts,references,examples,README.md,LICENSE $d` |

目录按本地运行的工具列出，远程会话要核实对应环境。复制后重新打开会话，让助手使用已安装 `requirements.txt` 的 Python 环境。原表和报告放到自己的工作目录，避免跟着技能包一起分享。可复制这段话并按实际情况修改。

> 请用 china-customs-market-analysis 分析我上传的中国海关钓鱼竿出口 CSV，范围为全部贸易伙伴。生成六页 Excel，告诉我有哪些数据预警、国内主要注册地省份、最值得先核查的三个市场，以及每个市场下一步该问什么。

本项目使用 [MIT 许可证](LICENSE)。
