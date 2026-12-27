# PythonTools — 嵌入式与数据处理工具集

一组面向嵌入式开发与日常数据处理的工具集：Python 脚本（音频、LVGL 字体、串口、发票查重、CLI 启动等），以及桌面应用（SSCOM 串口助手、PortMonitor 端口监视）。

> **技术栈**：SSCOM 串口助手是 **C++ Qt6**（`sscom-qt/`）。PortMonitor 端口监视也是 **C++ Qt6**（`portmonitor-qt/`），只做串口、USB 和 USB SCSI。

仓库：[sunguangxian/Tools](https://github.com/sunguangxian/Tools)

---

## 目录

- [快速开始](#快速开始)
- [工具一览](#工具一览)
- [1. WAV ↔ C 数组](#1-wav--c-数组互转-wav_to_c_arraypy)
- [2. LVGL 字体助手](#2-lvgl-字体助手-lvgl_font_toolpy)
- [3. 串口波形显示](#3-串口波形显示-serial_waveform)
- [4. 串口长度帧校验](#4-串口长度帧校验-serial_toolsserial_frame_checkpy)
- [5. 数据波形绘图](#5-数据波形绘图-数据波形生成器py)
- [6. 发票查重](#6-发票查重-fapiao_checkpy)
- [7. CLI 启动器](#7-cli-启动器-start_grokbat)
- [8. 猫猫云 Clash 解密](#8-猫猫云-clash-配置解密-maomaoyun_clashpy)
- [9. USB 串口挂到 WSL](#9-usb-串口挂到-wsl-usb_serial-wslps1)
- [10. SSCOM 串口助手](#10-sscom-串口助手-sscom-qt)
- [11. PortMonitor 端口监视](#11-portmonitor-端口监视-portmonitor-qt)
- [12. SpeedCat Clash 解密](#12-speedcat-clash-配置解密-speedcat_clashpy)
- [13. DMR 误码率监测](#13-dmr-误码率监测-dmr_ber_monitor)
- [14. 开市客批量开票与导出](#14-开市客批量开票与导出-costco_invoice)
- [环境与依赖](#环境与依赖)
- [用 run.bat 启动](#用-runbat-启动)
- [协作说明](#协作说明)

---

## 快速开始

```bash
# 克隆
git clone https://github.com/sunguangxian/Tools.git
cd Tools

# 安装依赖（推荐）
py -m pip install -r requirements.txt

# 任选一种方式运行
py wav_to_c_array.py
# 或双击 run.bat，从菜单选择
```

Windows 建议用 `py` 启动器；也可用 `python`。

---

## 工具一览

| # | 工具 | 路径 | 类型 |
|---|------|------|------|
| 1 | WAV ↔ C 数组 | `wav_to_c_array.py` | GUI |
| 2 | LVGL 字体助手 | `lvgl_font_tool.py` | GUI（需 Node/`lv_font_conv`） |
| 3 | 串口波形显示 | `serial_waveform/serial_waveform_gui.py` | GUI（PyQt5） |
| 4 | 串口长度帧校验 | `serial_tools/serial_frame_check.py` | CLI |
| 5 | 数据波形绘图 | `数据波形生成器.py` | GUI |
| 6 | 发票查重 | `fapiao_check.py` | GUI |
| 7 | Grok/Codex/Antigravity 启动器 | `start_grok.bat` | Windows |
| 8 | 猫猫云 Clash 解密 | `maomaoyun_clash.py` | CLI |
| 9 | USB→WSL 串口 | `usb_serial-wsl.ps1` | PowerShell（需 usbipd） |
| 10 | SSCOM 串口助手 | `sscom-qt/` | C++ / Qt6 |
| 11 | PortMonitor 端口监视 | `portmonitor-qt/` | C++ / Qt6 |
| 12 | SpeedCat Clash 解密 | `speedcat_clash.py` | CLI |
| 13 | DMR 误码率监测 | `dmr_ber_monitor/` | GUI（tkinter）/ CLI |
| 14 | 开市客批量开票与导出 | `costco_invoice/` | GUI（tkinter） |

---

## 1. WAV ↔ C 数组互转 (`wav_to_c_array.py`)

**专为嵌入式音频播放设计。**

- **WAV → C 数组**：批量将目录下 WAV 转为带完整 Header 的 C 数组。
- **C 数组 → WAV**：从 C 文件还原 WAV，字节级一致。
- **GUI**：目录/文件选择与实时日志。

```bash
py wav_to_c_array.py
```

---

## 2. LVGL 字体助手 (`lvgl_font_tool.py`)

LVGL 字库瘦身与管理。

- 从现有 LVGL `.c` 字库逆向提取字符/图标码点。
- 递归扫描工程，提取源码中的汉字等非 ASCII 字符。
- 可手动编辑字符集，或追加 Unicode 图标码点（如 FontAwesome）。
- 一键调用 `lv_font_conv` 生成标准 C 字库。

**前提**：安装 [Node.js](https://nodejs.org/)，并安装转换工具：

```bash
npm install -g lv_font_conv
```

（工具内部也可通过 `npx lv_font_conv` 尝试运行。）

```bash
py lvgl_font_tool.py
```

---

## 3. 串口波形显示 (`serial_waveform/`)

实时串口数据可视化（多通道），基于 PyQt5 + pyqtgraph。

```bash
py serial_waveform/serial_waveform_gui.py
```

依赖见 `requirements.txt` 中的 `pyserial`、`numpy`、`pyqtgraph`、`PyQt5`。

---

## 4. 串口长度帧校验 (`serial_tools/serial_frame_check.py`)

校验 DT/PCM/DATA 等「长度前缀 + 二进制 payload」串口协议。

不按「每次 read 多少字节」判断，而是把串口当连续字节流，按协议重新组帧：

```text
+DT=<len>,<payload>\r\n
```

例如 `EXPECT_LEN = 320` 时，一帧大约：

```text
len("+DT=320,") + 320 + len("\r\n") = 330 bytes
```

### 主要功能

- 长度组帧：处理半帧、粘包、前导垃圾字节。
- 独立 RX 线程（默认），避免日志/写文件阻塞读串口。
- 日志：系统时间、相对时间、帧间隔、CRC32、`dropped`/`bad`；若 payload 含设备 tick，另输出 `dev_dt`。
- 可选 CSV 输出（配置区 `LOG_TO_FILE`）。
- 对比模式：`none` / `first` / `file_loop` / `file_seq` / `seq`。
- 协议可配：默认 `+DT=`，可改 `PREFIX` / `EXPECT_LEN` 等。

### 使用方法

```bash
py -m pip install pyserial   # 或 pip install -r requirements.txt
py serial_tools/serial_frame_check.py
```

启动后会**列出可用串口与常用波特率供选择**。其余参数在脚本顶部「配置区」修改，例如：

```python
PREFIX = b"+DT="
EXPECT_LEN = 320
COMPARE_MODE = "none"
# seq 示例：
# COMPARE_MODE = "seq"
# SEQ_OFFSET = 0
# SEQ_SIZE = 4
# SEQ_ENDIAN = "little"
# FIXED_TAIL_SKIP = 4
# DEV_TICK_OFFSET = 4
# DEV_TICK_SIZE = 4
# DEV_TICK_ENDIAN = "little"
# DEV_TICK_UNIT = "ms"
# FIXED_TAIL_SKIP = 8
```

### 判断标准（摘要）

- 持续 `OK len=320` 且 `bad`/`dropped` 不涨 → 协议格式基本正常（助手看到「粘包/半包」不代表设备异常）。
- `bad`/`dropped` 持续增加 → 字节流格式错误、丢字节、波特率/线材等问题。
- `LEN_BAD` → 优先核对 `EXPECT_LEN` 是否与设备 `PCM_FRAME_SIZE` 一致。
- `seq` / `file_seq` 跳变或 `DIFF` → 可能丢帧、重复、漏收或参考数据不一致。
- `dev_dt` 正常而 `dt` 偏大 → 设备定时正常、PC 收包偏慢；`dev_interval=WARN` 优先查设备侧。

---

## 5. 数据波形绘图 (`数据波形生成器.py`)

在文本框中粘贴一串整数（空格 / 逗号 / 换行分隔），用 matplotlib 绘制折线图，便于快速查看采样序列。

> 说明：当前版本是「已有数据 → 绘图」，不会自动生成正弦/方波，也不导出文件。

```bash
py 数据波形生成器.py
```

---

## 6. 发票查重 (`fapiao_check.py`)

扫描目录下 PDF 发票，解析代码/号码/日期/金额/税号等，按「发票代码 + 发票号码」查重，并导出 `发票查重结果.xlsx`。

```bash
py fapiao_check.py
```

额外依赖：`pandas`、`pdfplumber`、`openpyxl`（已写入 `requirements.txt`）。

---

## 7. CLI 启动器 (`start_grok.bat`)

在最近使用的目录里启动 Grok、Codex 或 Antigravity。可选手工具、目录、是否在 WSL 中启动、是否走本机 VPN 代理。

- **运行**：双击 `start_grok.bat`，或在 `run.bat` 菜单中选择对应项。
- **配置**：同目录 `cli_launcher.json`（`vpnPort`、`useVpn`、`wsl`、`tool`、`recentDirs`）。`tool` 为 `grok` / `codex` / `antigravity`。已保存的 `gemini` 会按 Antigravity 打开。最近目录最多 20 个。若仍有旧名 `grok_launcher.json`，首次启动会改名为 `cli_launcher.json`。该文件仅本机保存，**不进版本库**。
- **代理**：仅勾选「使用本机 VPN」时设置 `HTTP_PROXY` / `HTTPS_PROXY`；默认端口 `10090`。
- **Windows**：Grok / Antigravity 在所选目录开 `cmd`。启动 Antigravity 前检测终端沙箱：`processmodel.dll` 同时导出 `QueryProcessSecurityEnvironmentSupport` 和 `CreateProcessSecurityEnvironment` 时执行 `agy --mode=auto`，否则执行 `agy --dangerously-skip-permissions`。只有 Experimental 导出不算支持。Codex 由 npm 装为 `codex.ps1`，故用 PowerShell 启动。
- **WSL**：勾选后将 Windows 路径转为 WSL 路径，再执行 `grok`、`codex` 或 `agy`。优先 `$HOME/.grok/bin`、`$HOME/.local/bin`、`$HOME/.npm-global/bin`。配置里的 `tool` 仍写 `antigravity`。`unshare --user true` 成功时执行 `agy --mode=auto`，失败时执行 `agy --dangerously-skip-permissions`。

---

## 8. 猫猫云 Clash 配置解密 (`maomaoyun_clash.py`)

将猫猫云客户端加密的 `config.yaml` 解成明文 Clash/mihomo 配置。

```bash
py -m pip install cryptography
py maomaoyun_clash.py
# 或指定路径
py maomaoyun_clash.py <加密文件> <明文输出>
```

默认读脚本同目录 `config.yaml`，写出 `config.decrypted.yaml`。

**注意**：明文含节点密码。`config.yaml` 与 `config.decrypted.yaml` 已在 `.gitignore`，勿外传或提交。

---

## 9. USB 串口挂到 WSL (`usb_serial-wsl.ps1`)

在 Windows 上用 [usbipd-win](https://github.com/dorssel/usbipd-win) 将 USB 设备 attach/detach 到 WSL，并列出 `/dev/ttyACM*`、`/dev/ttyUSB*`。

```powershell
# 建议以管理员或已授权 usbipd 的环境运行
powershell -ExecutionPolicy Bypass -File .\usb_serial-wsl.ps1
```

菜单：`[0]` Attach · `[1]` Detach · `[2]` Status · `[q]` 退出。

---


## 10. SSCOM 串口助手 (`sscom-qt/`)

Qt6 串口调试助手，布局和功能参考 SSCOM V5.13.1：**仅串口**（无 TCP/IP）。说明与构建见 [`sscom-qt/README.md`](sscom-qt/README.md)。

```bash
cmake -S sscom-qt -B sscom-qt/build -DCMAKE_BUILD_TYPE=Release
cmake --build sscom-qt/build -j
```

**不在** `run.bat` 菜单中（非 Python）。Windows 上把 `CMAKE_PREFIX_PATH` 指到本机 Qt6。

---

## 11. PortMonitor 端口监视 (`portmonitor-qt/`)

Qt6 程序，只监视 **串口**、**USB**、**USB SCSI**。深色界面：设备树、数据表 / 行视图 / 终端 / 转储 / SCSI、底部 HEX。不需要注册或登录，也不附带内核驱动。

- 串口监视不打开、不占用 COM。其它程序可以继续使用该口；字节从 USB 串口的传输里取出。板载串口和虚拟串口不在 USB 上，不能这样旁路。
- 实时监视依赖本机 [USBPcap](https://desowin.org/usbpcap/)，并且要以管理员身份运行。本程序不代发串口数据。
- SCSI 只解码 Bulk-Only。离线可打开 `.pcap` / `.pcapng`，示例在 `portmonitor-qt/samples/usb-msc-sample.pcap`。

说明与构建见 [`portmonitor-qt/README.md`](portmonitor-qt/README.md)。**不在** `run.bat` 菜单中。

---

## 12. SpeedCat Clash 配置解密 (`speedcat_clash.py`)

把 SpeedCat 写在本机的加密 Clash/mihomo 配置解成明文。

```bash
py -m pip install cryptography
py speedcat_clash.py
# 或指定路径
py speedcat_clash.py <加密文件> <明文输出>
```

默认读取 `%APPDATA%\SpeedCat\SpeedCat\config.yaml` 和 `profiles\*.yaml`，在脚本同目录写出 `speedcat.config.decrypted.yaml`、`speedcat.<配置 id>.decrypted.yaml`。

**注意**：明文含节点密码。`speedcat*.decrypted.yaml` 已在 `.gitignore`，勿外传或提交。`config.yaml` 是客户端合并后的运行配置，`profiles` 里是订阅原文。

---

## 13. DMR 误码率监测 (`dmr_ber_monitor/`)

针对无法修改源码的 PC 测试软件，非侵入式长时间监测 DMR Radio 误码率（BER）并落盘 CSV、输出统计汇总。提供 **tkinter 轻量桌面 GUI**（`dmr_ber_monitor_gui.py`，无额外界面库依赖，`run.bat` 及无参数运行 `dmr_ber_monitor.py` 默认启动）和 **CLI**（`dmr_ber_monitor.py --cli`）两种入口，共用同一套双模式采集核心。

### 采集方式（双模式）

- **Win32 控件文本读取（默认优先）**：通过 `WM_GETTEXT` 读取标准控件文本，零额外依赖、速度快；若本机安装了 `uiautomation`，也会自动增强读取。
- **屏幕区域 OCR 识别（自动回退）**：当控件文本不可读或解析失败时，自动截取该区域并调用 Windows 内置 `Windows.Media.Ocr` 识别（通过常驻 PowerShell 子进程，配合 `Pillow` 灰度/反色/放大/对比度预处理，无需下载额外 OCR 模型）。

### 使用方法

```bash
# GUI 桌面版（推荐；无参数运行 dmr_ber_monitor.py 也会自动启动 GUI）
py dmr_ber_monitor/dmr_ber_monitor_gui.py

# CLI 交互式向导
py dmr_ber_monitor/dmr_ber_monitor.py --cli

# 指定 OCR 区域直接运行（采样 2s，阈值 1%）
py dmr_ber_monitor/dmr_ber_monitor.py --mode ocr --bbox 100,200,260,240 --interval 2 --threshold 1

# 指定控件句柄（优先 Win32，失败自动回退 OCR）
py dmr_ber_monitor/dmr_ber_monitor.py --mode auto --hwnd 0x001204A8 --interval 1 --only-changed

# 对已保存的 CSV 日志重新输出统计汇总
py dmr_ber_monitor/dmr_ber_monitor.py --summary dmr_ber_monitor/ber_logs/ber_20261225_120000.csv --threshold 1
```

- 日志默认保存到 `dmr_ber_monitor/ber_logs/ber_YYYYMMDD_HHMMSS.csv`（`utf-8-sig`，Excel 可直接打开），**每条记录立即 `flush`**，防止长时间测试中断丢失数据。
- 按 `Ctrl+C` 或达到 `--duration` 后自动输出统计汇总：最小值 / 最大值 / 平均值 / 中位数 / 标准差 / P95 / P99 / 零误码率 / 区间分布 / 超限次数与最长连续超限。
- 常用参数：`--interval`（采样间隔秒）、`--duration`（总时长秒，0 为不限）、`--threshold`（告警阈值 %）、`--regex`（自定义提取正则，取第 1 捕获组）、`--unit auto|percent|ratio`、`--only-changed`。
- `ber_logs/` 已加入 `.gitignore`，不会提交运行日志与 `last_config.json`。

---

## 14. 开市客批量开票与导出 (`costco_invoice/`)

面向开市客（Costco China）APP 的批量开发票与发票导出 GUI 工具。

### 主要功能

- **凭据获取**：支持**电脑端手动短信登录**（打开本地浏览器由用户手动完成腾讯滑块验证后发送短信验证码并自动获取 Token）、直接粘贴 `costco-authorization` Token，或点击「从 HAR 导入」自动从抓包 `.har` 文件提取。
- **时间段与渠道筛选**：支持自定义开始/结束日期（`YYYY-MM-DD`）及「本月 / 上月 / 近30天 / 近90天 / 本年」快捷预设，可按全部 / 门店(WH) / 电商(EC) 筛选。
- **发票信息设置与校验**：支持企业/个人抬头、数电普票/专票、税号、邮箱、开户行、账号、地址等配置并本地保存；内置 **GB 32100-2015 18位统一社会信用代码 Mod-31 校验**、邮箱/银行账号/电话格式校验，并支持调用开市客接口**联网检索并自动填充企业抬头**。
- **批量开发票**：自动查询所选时间段内每笔订单的开票状态，一键为所有未开票订单批量申请开具电子发票（自动过滤退货单，提交前弹窗汇总确认）。
- **加油个人票批量换开**：自动识别加油站（`FUELSTATION`）默认开具的「个人」发票，一键校验换开资格并批量换开为公司发票。
- **批量导出发票**：一键下载时间段内所有已开发票 PDF（优先百望直链，无直链时自动回退开市客 PDF 代理接口），并生成 `开市客发票汇总_<开始>_<结束>.xlsx`。

```bash
# 首次使用可双击 costco_invoice/install_deps.bat 安装专属依赖
py costco_invoice/costco_invoice.py
```

**注意**：本机配置 `costco_invoice/costco_invoice_config.json`（含 Token 与发票抬头信息）及默认导出目录 `costco_invoice/costco_invoices/` 已加入 `.gitignore`，不会提交到版本库。

---

## 环境与依赖

- **Python 3.x**（带 tkinter；多数 GUI 工具需要）
- **第三方**（见 `requirements.txt`）：

| 包 | 用途 |
|----|------|
| `pyserial` | 串口帧校验 / 串口波形 |
| `numpy` / `matplotlib` | 数值与绘图 |
| `pyqtgraph` / `PyQt5` | 串口波形 GUI |
| `cryptography` | 猫猫云 / SpeedCat 解密 |
| `pandas` / `pdfplumber` / `openpyxl` | 发票查重与 Excel 导出 |
| `Pillow` | DMR 误码率监测（截图与预处理，配合 Windows 内置 OCR） |
| `requests` | 开市客批量开票与发票导出 |

```bash
py -m pip install -r requirements.txt
```

独立工具子目录（如 `dmr_ber_monitor/`、`costco_invoice/`、`serial_waveform/`、`serial_tools/`）也各自提供 `requirements.txt` 与 `install_deps.bat`，双击对应目录下的 `install_deps.bat` 即可一键安装该工具所需依赖。

LVGL 字体助手另需 Node.js + `lv_font_conv`。  
USB→WSL 另需本机安装 `usbipd`。

SSCOM 与 PortMonitor 的 Qt 工程需 **CMake ≥ 3.16**、**Qt 6**（Widgets、SerialPort）与 C++17 编译器（MSVC / GCC / Clang）。详见 `sscom-qt/README.md`、`portmonitor-qt/README.md`。

---

## 用 run.bat 启动

在仓库根目录双击 `run.bat`（或命令行运行），按编号选择工具。

> 维护约定：新增可通过菜单启动的工具时，须同步改 `run.bat`、`README.md`、`requirements.txt`（详见 `AGENTS.md`）。

建议菜单编号示例（实现时与 `run.bat` 保持一致）：

1. WAV ↔ C 数组  
2. LVGL 字体助手  
3. 串口波形显示  
4. 串口长度帧校验  
5. 数据波形绘图  
6. 发票查重  
7. CLI 启动器（Grok / Codex / Antigravity）  
8. 猫猫云 Clash 解密  
9. USB 串口 → WSL  
10. SpeedCat Clash 解密  
11. DMR 误码率监测  
12. 开市客批量开票与导出  
0 / q. 退出  

也可直接：

```bash
py [脚本路径]
```

---

## 协作说明

面向 Codex / Cursor 等助手的仓库约定见根目录 [`AGENTS.md`](AGENTS.md)（功能变更须联动 README、`run.bat`、`requirements.txt`；提交信息中文 + Conventional Commits）。
