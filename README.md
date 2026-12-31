# WPS Mouse Swarm

[![WPS 多光标实录：分别计算销售额、毛利和毛利率，再汇总各门店销量并生成柱状图](docs/demo/wps-mouse-swarm.gif)](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4)

[完整录屏（MP4，约 15 秒）](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4) · 在 Mac 版 WPS 中处理 4 家门店的 48 笔模拟订单。

在 **DeepSeek Harness（DSH）或 Codex** 里说出需求，就能让 Mac 版 WPS 表格填数据、计算公式、绘制图表并保存结果。多个彩色光标会跟随每批操作，标出正在处理的区域。

> 用多光标新建一份销售分析报表。用 8 款产品、12 个月的模拟数据，按销售额排名，计算毛利率，再画一张月度销售额与毛利趋势图。

也可以先在 WPS 里保存一份已有的本地表格，再告诉助手要改什么。默认在**独立副本**中操作，保留原文件。

## 快速安装

需要在同一台 Mac 上使用能执行本地命令的 DSH 或 Codex、支持 JS 加载项的 WPS 桌面版，以及 Apple 命令行工具中的 Python 3.9+ 和 Swift。请先打开一次 WPS 完成初始化，保存文档并正常退出。缺少命令行工具时可运行 `xcode-select --install`。

**发给 DSH**

> 请下载并检查 https://github.com/Croky-zhao/wps-mouse-swarm 仓库，在仓库根目录运行 `/usr/bin/python3 scripts/install.py --target dsh` 安装到 DSH，然后运行 `/usr/bin/python3 scripts/swarm.py doctor` 检查环境。

安装后在 DSH 新会话中输入下面这行。命令和需求之间留一个空格。

```text
/wps-mouse-swarm 运行一次 WPS 多光标演示。
```

**发给 Codex**

> 请下载并检查 https://github.com/Croky-zhao/wps-mouse-swarm 仓库，在仓库根目录运行 `/usr/bin/python3 scripts/install.py --target codex` 安装到 Codex，然后运行 `/usr/bin/python3 scripts/swarm.py doctor` 检查环境。

安装后在 Codex 新对话中输入下面这行。

```text
$wps-mouse-swarm 运行一次 WPS 多光标演示。
```

## 手动安装与升级

使用终端时，先克隆仓库，也可以[下载源码 ZIP](https://github.com/Croky-zhao/wps-mouse-swarm/archive/refs/heads/main.zip) 并进入解压后包含 `SKILL.md` 的目录。

```sh
git clone https://github.com/Croky-zhao/wps-mouse-swarm.git
cd wps-mouse-swarm
```

按使用的客户端选择安装命令。两者都用时，各执行一次即可。

| 客户端 | 安装命令 | 默认安装目录 |
| --- | --- | --- |
| DSH | `/usr/bin/python3 scripts/install.py --target dsh` | `~/.dsh/skills/wps-mouse-swarm` |
| Codex | `/usr/bin/python3 scripts/install.py --target codex` | `~/.codex/skills/wps-mouse-swarm` |

- 自定义目录遵循 `DSH_HOME` 或 `CODEX_HOME`。原有的 `/usr/bin/python3 scripts/install.py` 仍默认安装到 Codex。
- 若只想在一个项目中使用 DSH，请改用 `/usr/bin/python3 scripts/install.py --target dsh --project "/已有项目的根目录"`。技能放在该项目的 `.dsh/skills/wps-mouse-swarm` 下。请用实际路径替换示例，从对应项目启动 DSH。同名技能优先使用项目版本。
- 安装后可以运行 `/usr/bin/python3 scripts/swarm.py doctor` 检查环境。安装器只复制技能文件，不修改模型配置。升级时用最新版源码重新执行对应命令，安装器会备份可识别的未修改旧版，遇到本地改动会停止并保留原文件。

## 用自己的表格试试

可以直接描述需求，也可以在开头加上 DSH 的 `/wps-mouse-swarm` 或 Codex 的 `$wps-mouse-swarm` 来指定技能。

| 任务 | 可以这样说 |
| --- | --- |
| 分析当前表格 | 用多光标按门店汇总当前 WPS 订单表。在新工作表里列出订单量、销量和销售额，再画一张销量柱状图。 |
| 处理指定文件 | 用多光标给当前目录里的「订单.xlsx」补齐销售额、毛利和毛利率，保留已有内容。 |
| 录制过程 | 用多光标新建一份模拟销售报表，把 WPS 窗口和光标录成 MP4。 |

DSH 和 Codex 共用一个 WPS 表格加载项。首次执行任务时会自动注册。如果提示需要重新加载，请保存文档、正常退出 WPS，再重试。运行时保持目标窗口可见，避免移动窗口、缩放或切换工作表。执行完成后，助手会给出经过校验的结果文件。

## 使用范围

- 支持新建表格和本地 XLSX。当前表格使用上次保存的版本。可信的普通二进制 XLS、ET 文件可先在 WPS 中转换为 XLSX 副本。加密文件、宏、受保护的目标区域和部分复杂布局有限制。
- 自定义任务最多同时展示 16 个光标。WPS 分批处理操作，透明叠加层按实际位置显示进度。光标数量取决于当前任务，不代表独立 AI 或系统鼠标的数量。内置演示还包含少量装饰光标。
- 实时操作需要本机文件访问、启动 WPS 和本机回环通信权限。如果客户端提示审批，请核对相关命令。仅有远程终端或网页对话时，无法在本机显示光标。
- 运行副本保存在 `~/Library/Application Support/WPSMouseSwarm/Runs`。助手处理请求时可能读取单元格内容，使用敏感表格前请检查所选模型和客户端的数据使用设置。
- 可选录屏需要 macOS 15 或更高版本、相应的 SDK 和屏幕录制权限。录屏不含音频。录制前请检查 WPS 窗口中是否有私人信息。

## 卸载

仅卸载某个客户端的技能时，移除该客户端安装目录下的 `wps-mouse-swarm` 文件夹即可。若两个客户端都不再使用，在仓库根目录执行 `/usr/bin/python3 scripts/swarm.py remove` 可移除共用加载项。重启 WPS 后生效，已保存的报表和备份仍会保留。

[技能说明](SKILL.md) · [任务格式和示例](references/plan.md) · [第三方组件及许可](assets/NOTICE.txt)

本项目使用了 [Mouse Swarm](https://github.com/ruvnet/mouse-swarm) 的光标效果和 [WPS Skills](https://github.com/lc2panda/wps-skills) 的加载项实现思路与部分单元格操作代码。
