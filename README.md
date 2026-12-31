# WPS Mouse Swarm

[![WPS 多光标实录：分别计算销售额、毛利和毛利率，再汇总各门店销量并生成柱状图](docs/demo/wps-mouse-swarm.gif)](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4)

[完整录屏（MP4，约 15 秒）](https://github.com/Croky-zhao/wps-mouse-swarm/raw/refs/heads/main/docs/demo/wps-mouse-swarm.mp4) · 在 Mac 版 WPS 中处理 4 家门店的 48 笔模拟订单。

一个在 Mac 版 WPS 表格中运行的 Codex Skill。用中文描述想做的报表，Codex 读取工作簿并安排任务，WPS 负责写入数据、计算公式、创建图表和保存。屏幕上的彩色光标会标出每批已完成的操作。

> 用多光标新建一份销售分析报表。用 8 款产品、12 个月的模拟数据，按销售额排名，计算毛利率，再画一张月度销售额与毛利趋势图。

也可以打开一份已有的本地表格，保存后在 Codex 里直接说需求。默认在**独立副本**中操作，保留原文件。

## 安装

需要 macOS、Codex、支持 JS 加载项的 WPS 桌面版，以及 Apple 命令行工具中的 Python 3.9+ 和 Swift。首次使用前，请打开一次 WPS 完成初始化，保存文档并正常退出。若缺少命令行工具，运行 `xcode-select --install`。

**让 Codex 安装**。把下面这句话发给 Mac 上的 Codex。

> 请从 https://github.com/Croky-zhao/wps-mouse-swarm 下载并检查这个技能，运行仓库里的 scripts/install.py 安装，然后检查运行环境。

**手动安装**。也可以在终端中执行以下命令。

```sh
git clone https://github.com/Croky-zhao/wps-mouse-swarm.git
cd wps-mouse-swarm
/usr/bin/python3 scripts/install.py
/usr/bin/python3 scripts/swarm.py doctor
```

也可[下载源码 ZIP](https://github.com/Croky-zhao/wps-mouse-swarm/archive/refs/heads/main.zip)，解压后在包含 `SKILL.md` 的目录运行最后两条命令。安装器将技能复制到 `$CODEX_HOME/skills/wps-mouse-swarm`，默认位置为 `~/.codex/skills/wps-mouse-swarm`。

## 试一试

安装后在 Codex 中开启新对话，任选一种方式开始。

| 任务 | 发给 Codex 的话 |
| --- | --- |
| 先看效果 | 用 `$wps-mouse-swarm` 运行一次内置经营报表演示。 |
| 分析当前表格 | 用多光标按门店汇总当前 WPS 订单表。在新工作表里列出订单量、销量和销售额，再画一张销量柱状图。 |
| 处理指定文件 | 用多光标给附件中的订单表补齐销售额、毛利和毛利率，保留已有内容。 |
| 录制过程 | 用多光标新建一份模拟销售报表，把 WPS 窗口和光标录成 MP4。 |

第一次运行会注册专用的 WPS 表格加载项。如果提示需要重新加载，请保存文档、正常退出 WPS，再重试。执行时保持目标窗口可见，避免移动窗口、缩放或切换工作表。执行完成后，Codex 会给出经过校验的结果文件。

## 使用范围

- 支持新建表格和本地 XLSX。当前表格使用上次保存的版本。可信的普通二进制 XLS、ET 文件可先在 WPS 中转换为 XLSX 副本。加密文件、宏、受保护的目标区域和部分复杂布局有限制。
- 自定义任务最多同时展示 16 个光标。WPS 分批处理操作，透明叠加层按实际位置显示进度。光标数量取决于当前任务，不代表多个独立 AI 或系统鼠标。内置演示还包含少量装饰光标。
- 加载项与执行脚本通过本机回环地址通信。运行副本保存在 `~/Library/Application Support/WPSMouseSwarm/Runs`。Codex 处理请求时可能读取单元格内容，使用敏感表格前请检查自己的数据使用设置。
- 可选录屏需要 macOS 15 或更高版本、相应的 SDK 和屏幕录制权限。录屏不含音频。录制前请检查 WPS 窗口中是否有私人信息。

## 维护

在仓库根目录执行 `/usr/bin/python3 scripts/swarm.py remove` 可移除专用 WPS 加载项。重启 WPS 后生效，已保存的报表和备份仍会保留。若需同时卸载 Codex 技能，请单独移除安装目录下的 `wps-mouse-swarm` 文件夹。

[技能说明](SKILL.md) · [任务格式和示例](references/plan.md) · [第三方组件及许可](assets/NOTICE.txt)

本项目使用了 [Mouse Swarm](https://github.com/ruvnet/mouse-swarm) 的光标效果和 [WPS Skills](https://github.com/lc2panda/wps-skills) 的加载项实现思路与部分单元格操作代码。
