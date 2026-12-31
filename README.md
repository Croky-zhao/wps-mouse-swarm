# WPS Mouse Swarm

[![WPS 多光标实录：分别计算销售额、毛利和毛利率，再汇总各门店销量并生成柱状图](docs/demo/wps-mouse-swarm.gif)](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4)

[完整录屏（MP4，约 15 秒）](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4) · 在 Mac 版 WPS 中处理 4 家门店的 48 笔模拟订单。

在 **DeepSeek Harness（DSH）或 Codex** 里说出需求，让桌面版 WPS 表格填数据、算公式、画图并保存结果。多个彩色光标跟随每批操作，标出正在处理的区域。已有表格默认在**独立副本**中处理，保留原文件。

> 用多光标新建一份销售分析报表。用 8 款产品、12 个月的模拟数据，按销售额排名，计算毛利率，再画一张月度销售额与毛利趋势图。

安装器会自动识别 Windows 和 macOS。`--target` 只选择客户端。

| 系统 | 需要的本机环境 | 验证进度 |
| --- | --- | --- |
| Windows 10/11（预览） | 原生 Python 3.11+，推荐 64 位 3.12。WPS 表格须提供 `KET.Application` COM 接口 | 已测试模拟表格操作、光标绘制和 MP4 编码，仍需 Windows 实机验证 WPS 联动、定位和取景 |
| macOS | 支持 JS 加载项的 WPS 桌面版，Apple 命令行工具中的 Python 3.9+ 和 Swift | 已在 Apple 芯片 Mac 上操作真实 WPS，顶部录屏来自 macOS |

## 让助手安装

请先打开一次 WPS 表格，完成首次启动设置。助手需要能在**装有 WPS 的同一台电脑**的桌面会话中执行本地命令。纯网页对话、无桌面的远程终端和 WSL 无法直接展示这套效果。

**发给 DSH**

> 请下载并检查 https://github.com/Croky-zhao/wps-mouse-swarm 仓库，用本机 Python 在仓库根目录执行 `scripts/install.py --target dsh`，再用同一版本的 Python 执行 `scripts/swarm.py doctor` 检查环境。Windows 请用原生 Python。

安装后在 DSH 新会话中输入下面这行，命令和需求之间留一个空格。

```text
/wps-mouse-swarm 运行一次 WPS 多光标演示。
```

**发给 Codex**

> 请下载并检查 https://github.com/Croky-zhao/wps-mouse-swarm 仓库，用本机 Python 在仓库根目录执行 `scripts/install.py --target codex`，再用同一版本的 Python 执行 `scripts/swarm.py doctor` 检查环境。Windows 请用原生 Python。

安装后在 Codex 新对话中输入下面这行。

```text
$wps-mouse-swarm 运行一次 WPS 多光标演示。
```

## 手动安装与升级

[下载源码 ZIP](https://github.com/Croky-zhao/wps-mouse-swarm/archive/refs/heads/main.zip) 并解压，或者运行 `git clone https://github.com/Croky-zhao/wps-mouse-swarm.git`。进入包含 `SKILL.md` 的目录。下方以 DSH 为例，安装到 Codex 时将 `dsh` 换成 `codex`。

### Windows PowerShell

```powershell
py -3 scripts/install.py --target dsh
py -3 scripts/swarm.py doctor
```

- 若没有 `py`，可改用已配置好的 `python`。请用同一个 Python 版本安装和运行。安装器会在 `%LOCALAPPDATA%\WPSMouseSwarm` 下创建独立环境，通过 pip 安装 pywin32 和 Pillow，两个客户端可共用。无需管理员权限，无需安装 WPS JS 加载项。
- 如需录屏，在安装命令末尾加 `--with-recording`，额外安装 imageio-ffmpeg。`--offline` 仅复制技能文件，适用于已备好依赖或只做离线预检的环境。
- `doctor` 检查依赖和 WPS COM 注册情况。若找不到 `KET.Application`，请检查是否已安装本地 WPS 表格且版本支持 COM。当前表格读取失败时，先将表格保存为本地 XLSX，再明确给出路径。
- 可用 `py -3 scripts/swarm.py run --output-dir .\outputs` 做首次实机检查。它会新建演示副本，运行三屏填表并核验 503 个单元格、374 个公式和 7 张图表。正常完成后末行显示结果路径。Windows 工作副本位于 `%LOCALAPPDATA%\WPSMouseSwarm\Runs`。

### macOS 终端

```sh
/usr/bin/python3 scripts/install.py --target dsh
/usr/bin/python3 scripts/swarm.py doctor
```

若缺少命令行工具，运行 `xcode-select --install`。第一次执行表格任务时会自动注册共用的 WPS 表格加载项。若提示需要重新加载，请保存文档、正常退出 WPS 再重试。加载项通过本机回环地址与运行脚本通信。工作副本位于 `~/Library/Application Support/WPSMouseSwarm/Runs`。

### 安装位置与升级

- DSH 默认安装在 `~/.dsh/skills/wps-mouse-swarm`，Codex 默认安装在 `~/.codex/skills/wps-mouse-swarm`。`~` 为当前用户目录。设置了 `DSH_HOME` 或 `CODEX_HOME` 时使用对应目录。省略 `--target` 仍默认安装到 Codex。
- 若仅在一个项目中使用 DSH，在安装命令末尾加 `--project "已有项目的根目录"` 并填入实际路径。技能保存在项目的 `.dsh/skills/wps-mouse-swarm` 下，项目版本优先。
- 使用最新版源码重新执行安装命令即可升级。安装器会备份可识别的未修改旧版，遇到本地改动会停止并保留原文件。它不会改动模型配置。

## 用自己的表格试试

可以直接描述需求，也可以在开头加上 DSH 的 `/wps-mouse-swarm` 或 Codex 的 `$wps-mouse-swarm` 来指定技能。

| 任务 | 可以这样说 |
| --- | --- |
| 分析当前表格 | 用多光标按门店汇总当前 WPS 订单表。在新工作表里列出订单量、销量和销售额，再画一张销量柱状图。 |
| 处理指定文件 | 用多光标给当前目录里的「订单.xlsx」补齐销售额、毛利和毛利率，保留已有内容。 |
| 录制过程 | 用多光标新建一份模拟销售报表，把 WPS 窗口和光标录成 MP4。 |

请保持 WPS 目标窗口可见，标题栏中应能看到工作副本文件名。运行中不要移动、缩放、最小化或切换工作表。完成后，助手会给出经过校验的结果文件。

## 使用范围

- 支持新建工作簿和本地 XLSX。当前工作簿请先保存。可信的旧版 XLS、ET 可先另存为 XLSX。加密文件、宏、受保护区域和部分复杂冻结、筛选或拆分布局有限制。
- 自定义任务最多同时显示 16 个光标。WPS 分批执行操作，透明窗口在对应的单元格上显示进度。光标数量取决于当前任务，不代表独立 AI 或系统鼠标的数量。Mac 内置演示还有少量装饰光标。
- 助手可能读取单元格内容。处理敏感表格前请检查客户端和模型的数据使用设置。
- 可选的 MP4 录屏不含音频。录制前请检查 WPS 窗口中是否有私人信息。Windows 只请求目标窗口画面并合成光标，若无法获取画面会停止录制。macOS 录屏需要 15+、相应的 SDK 和屏幕录制权限。

## 卸载

移除对应客户端的 `wps-mouse-swarm` 技能目录即可。Windows 不注册 WPS 加载项。两个客户端都不再使用时，可单独移除 `%LOCALAPPDATA%\WPSMouseSwarm` 下由安装器创建的 `py…-v1` 环境目录，请保留 `Runs` 里的工作副本。macOS 可在仓库根目录执行 `/usr/bin/python3 scripts/swarm.py remove` 移除共用加载项，重启 WPS 后生效。

[技能说明](SKILL.md) · [任务格式和示例](references/plan.md) · [第三方组件及许可](assets/NOTICE.txt)

本项目使用了 [Mouse Swarm](https://github.com/ruvnet/mouse-swarm) 的光标效果和 [WPS Skills](https://github.com/lc2panda/wps-skills) 的加载项实现思路与部分单元格操作代码。
