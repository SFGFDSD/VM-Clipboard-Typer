# Hypervisor HID Transducer (`HypervisorHIDTransducer.vbs`)

> **跨虚拟化隔离边界的零驻留、双阶段多语言自举、带外物理层人机接口（HID）扫描码转导引擎架构规范与白皮书**  
> *A Zero-Footprint, Dual-Stage Polyglot, Out-of-Band Physical-Layer HID Scan-Code Synthesis Engine for VirtualBox & QEMU Isolation Boundaries*

![Spec](https://img.shields.io/badge/Specification-RFC--HID--2025-111827?style=for-the-badge)
![Architecture](https://img.shields.io/badge/Architecture-Dual--Stage_Polyglot-0F172A?style=for-the-badge)
![Guest Footprint](https://img.shields.io/badge/Guest_Footprint-0_Bytes_(Agentless)-0284C7?style=for-the-badge)
![Injection Plane](https://img.shields.io/badge/Injection_Plane-Win32_User32_P%2FInvoke-6D28D9?style=for-the-badge)
![Threading Model](https://img.shields.io/badge/Runtime-STA_Async_Pipeline-B45309?style=for-the-badge)
![Deliverable](https://img.shields.io/badge/Artifact-Monolithic_Single_File-059669?style=for-the-badge)

---

## 目录 (Table of Contents)

1. [执行摘要与问题域定义 (Executive Abstract)](#1-执行摘要与问题域定义-executive-abstract)
2. [系统架构：双阶段多语言自举与瞬态载荷流水线](#2-系统架构双阶段多语言自举与瞬态载荷流水线)
3. [形式化数学模型与状态机规约 (Formal Specification)](#3-形式化数学模型与状态机规约-formal-specification)
4. [Win32 非托管互操作与硬件扫描码合成引擎](#4-win32-非托管互操作与硬件扫描码合成引擎)
5. [故障安全机制与连续时空完整性监控](#5-故障安全机制与连续时空完整性监控)
6. [异构虚拟化平台兼容性与理论外延矩阵](#6-异构虚拟化平台兼容性与理论外延矩阵)
7. [标准操作规程 (SOP) 与生产级故障排查手册 (Runbook)](#7-标准操作规程-sop-与生产级故障排查手册-runbook)
8. [安全审计、威胁模型与权限隔离边界](#8-安全审计威胁模型与权限隔离边界)

---

## 1. 执行摘要与问题域定义 (Executive Abstract)

在现代企业级桌面虚拟化与系统仿真基础设施（涵盖 **Oracle VM VirtualBox** 与 **QEMU/KVM** 图形化前端）中，宿主机（Host OS）与客户机（Guest OS）之间的剪贴板状态同步传统上高度耦合于**带内半虚拟化通信通道（In-Band Paravirtualized Channels）**——例如 VirtualBox Guest Additions 内核模块、VirtIO-Serial 字符设备总线或 SPICE/QEMU Guest Agent 守护进程。

然而，在大量高安全等级或底层系统工程场景中，带内数据平面（In-Band Data Plane）往往处于物理隔离、未就绪或策略性熔断状态：

- **裸机引导与安装期（Pre-Boot / OS Installer Phase）**：目标客户机尚未完成基础内核部署与驱动挂载，带内代理进程处于真空状态；
- **气隙隔离与最小化硬化环境（Air-Gapped / Hardened Enclave）**：遵循最小攻击面原则（Principle of Least Privilege），禁止在客户机内植入任何第三方内核扩展或用户态守护程序；
- **异构与遗留操作系统（Exotic / Legacy Kernels）**：如自研微内核、嵌入式 RTOS、BSD 变体或无图形栈的纯文本系统，缺乏现成的 Guest Agent 生态支持；
- **灾难恢复与单用户维护控制台（Disaster Recovery / Emergency TTY）**：系统因驱动崩溃跌落至救援 Shell 或 BIOS/UEFI Firmware Setup 界面。

**`HypervisorHIDTransducer.vbs`** 从系统第一性原理出发，彻底绕过脆弱的带内内存共享协议，转而构建了一套**基于宿主机人机接口设备（HID）电信号语义模拟的带外物理层侧信道（Out-of-Band Physical-Layer Side-Channel）**。该引擎在宿主机用户态读取剪贴板高维文本流，经由动态编译的 C# 非托管互操作桥（P/Invoke Bridge），将其精确量化为带有建立/保持时间包络（Setup/Hold Timing Envelope）的硬件虚拟键码与扫描码序列，注入 Hypervisor 的底层输入捕获队列。

对于客户机而言，该过程在硬件抽象层（HAL）与真实操作员物理敲击 PS/2（i8042）或 USB-HID 键盘完全不可区分，从而以 **单个脚本文件（Monolithic Artifact）** 的极简交付形态，达成了绝对的 **客户机零侵入（Zero-Guest-Intrusiveness）** 与 **跨内核平台通用性（Hypervisor-Agnostic Universality）**。

---

## 2. 系统架构：双阶段多语言自举与瞬态载荷流水线

虽然在文件系统视图中仅呈现为单一的 `HypervisorHIDTransducer.vbs`，其内部实则采用了一种高度紧凑的 **双阶段多语言自举拓扑（Dual-Stage Polyglot Self-Bootstrapping Topology）**，在单文件内部融合了 **VBScript 引导层**、**PowerShell 编排层** 与 **内联 C# 非托管互操作微内核** 三重异构执行上下文。

### 2.1 阶段生命周期拆解

1. **Stage-0：WSH 词法自提取与微引导器（Micro-Loader）**
   - **入口环境**：依托 Windows 原生 Windows Script Host（WSH）解释器实现零依赖冷启动，强制启用 `Option Explicit` 静态符号约束以消除隐式变量污染。
   - **自省词法剥离**：通过 `Scripting.FileSystemObject` 以只读流方式打开 `WScript.ScriptFullName`（即脚本自身），逐行扫描并过滤出所有携带 `'>` 魔数前缀（Magic Prefix）的内嵌负载指令。
   - **瞬态 Unicode 序列化**：将剥离后的 Stage-1 载荷写入系统临时空间 `%TEMP%\vm_type.ps1`（强制启用覆盖写入与 UTF-16 Unicode 编码标记），构建隔离的执行工件。
   - **无窗 STA 异步拉起**：通过 `WScript.Shell.Run` 以 `WindowStyle = 0`（完全静默隐藏控制台窗口）和异步非阻塞模式拉起 Stage-1 运行时，并注入 `-NoProfile -STA -ExecutionPolicy Bypass` 参数集——其中 `-STA`（Single-Threaded Apartment）是访问 Windows OLE 剪贴板 COM 组件的强制并发模型约束。

2. **Stage-1：CLR 动态编译桥与硬件信号合成微内核**
   - **运行时编译织入**：利用 .NET Framework `Add-Type` 动态编译器在内存中将内联 C# `DllImport` 签名即时编译为 `W.K` 命名空间下的托管-非托管互操作存根（Managed-to-Unmanaged Thunk）。
   - **人机协同状态机与转导循环**：加载 `System.Windows.Forms` 剪贴板访问器，依次串联起预检审计（Pre-Flight Audit）、边沿触发目标捕获（Edge-Triggered Click-to-Arm）、焦点看门狗（Focus Watchdog）及确定性时序整形器。

### 2.2 端到端数据流与控制平面拓扑

```text
+===================================================================================+
|               Monolithic Artifact: HypervisorHIDTransducer.vbs                    |
+===================================================================================+
         |
         | [Stage-0: WSH Self-Introspection -> Strip "'>" Prefix]
         | [Serialize as UTF-16LE Transient Payload]
         v
+-----------------------------------+    powershell.exe -NoProfile -STA    +--------+
|  %TEMP%\vm_type.ps1 (Transient)   | ===================================> | CLR    |
+-----------------------------------+    WindowStyle=0 | Bypass Policy     | Host   |
                                                                           +--------+
                                                                               |
    +--------------------------------------------------------------------------+
    | [Stage-1: Inline C# Add-Type Compilation -> P/Invoke Bindings to user32.dll]
    v
+-----------------------------------------------------------------------------------+
|  (1) Clipboard Ingestion     [Windows.Forms.Clipboard]::GetText() + CRLF->LF      |
|  (2) Pre-Flight Audit Modal  WScript.Shell.Popup(150-Char Truncation, TopMost)    |
|  (3) HITL Target Arming FSM  GetAsyncKeyState(VK_LBUTTON) 20ms Edge Polling       |
|  (4) Settling Guardband      800ms Hardware Debounce & Context Stabilization      |
|  (5) Chronometric Synthesizer VkKeyScan + MapVirtualKey + keybd_event + CapsXOR   |
+-----------------------------------------------------------------------------------+
         |                                                         ^
         | [VirtualBox PS/2 or QEMU USB-HID Input Capture]         | [Continuous Check]
         v                                                         |
+-----------------------------------+                     +-------------------------+
|    Hypervisor Frontend Window     | ------------------> | GetForegroundWindow()   |
| (VirtualBox / QEMU / Agnostic VM) |  HWND Invariant     | Fail-Closed Watchdog    |
+-----------------------------------+                     +-------------------------+
```

---

## 3. 形式化数学模型与状态机规约 (Formal Specification)

### 3.1 人机协同目标捕获有限状态机（HITL Acquisition FSM）

为了彻底消除传统固定延时脚本在鼠标捕获（Mouse Capture）与窗口焦点切换时固有的竞争条件（Race Condition），引擎内部实现了一个确定性有限状态自动机（Deterministic Finite Automaton）：

$$\mathcal{M} = (S, \Sigma, \delta, s_0, F)$$

其中状态集合 $S = \{S_0, S_1, S_2, S_3, S_4, S_5, S_{\text{ABORT}}\}$ 的转移语义如下：

| 状态节点 | 工程语义 | 轮询采样/约束条件 | 转移目标 |
| :--- | :--- | :--- | :--- |
| **$S_0$ (Audit)** | 剪贴板预检确认 | 弹出 `TopMost (4096)` 系统级模态窗；展示前 150 字符摘要 | 用户点击 OK (`ret == 1`) $\rightarrow S_1$；取消或关闭 $\rightarrow S_{\text{ABORT}}$ |
| **$S_1$ (De-bounce)** | 确认动作释放屏障 | 周期 $T_s = 20\text{ms}$ 轮询 `GetAsyncKeyState(0x01) & 0x8000` | 检测到鼠标左键物理释放（低电平） $\rightarrow S_2$ |
| **$S_2$ (Arming)** | 虚拟机落点捕获等待 | 周期 $T_s = 20\text{ms}$ 低功耗自旋等待左键按下上升沿 | 捕获操作员点击虚拟机输入框动作（高电平） $\rightarrow S_3$ |
| **$S_3$ (Completion)** | 拖拽态消除屏障 | 等待左键完成物理释放下降沿，防止鼠标拖拽锁定键盘路由 | 检测到左键彻底抬起 $\rightarrow S_4$ |
| **$S_4$ (Settling)** | 硬件上下文稳定期 | 注入 $800\text{ms}$ 绝对静默窗口，等待 Hypervisor 完成鼠标/焦点接管 | 计时器期满 $\rightarrow S_5$（同时锚定 `$win = GetForegroundWindow()`） |
| **$S_5$ (Transduce)** | 码元级序列注入态 | 逐字符验证空间焦点不变性并合成扫描码脉冲 | 序列耗尽 $\rightarrow F$；焦点偏离 $\rightarrow S_{\text{ABORT}}$ |

### 3.2 码元级键盘状态布尔代数与时序积分模型

#### 大小写与修饰键补偿代数
针对任意可打印 ASCII 字符 $c \in [0x20, 0x7E]$，系统调用 `VkKeyScan(c)` 返回 16 位状态字 $R$，其低字节代表虚拟键码 $VK = R \land \text{0xFF}$，第 8 位表示布局原生 Shift 需求 $M_{\text{raw}} = (R \land \text{0x100}) \neq 0$。

鉴于宿主机物理 `Caps Lock` 锁存器状态 $L_{\text{caps}} = \text{GetKeyState}(0x14) \land 1$ 会干扰字母键的大小写输出，引擎对字母类字符实施异或门补偿逻辑：

$$M_{\text{eff}}(c) = \begin{cases} M_{\text{raw}}(c) \oplus L_{\text{caps}}, & \text{if } \text{IsLetter}(c) \\ M_{\text{raw}}(c), & \text{otherwise} \end{cases}$$

#### 吞吐量与传输延迟定量模型
对于长度为 $N$ 个有效转导字符的载荷序列，设其中需要激活 Shift 修饰键的字符占比为 $\alpha \in [0, 1]$，结合单字符内部固定的建立/保持时间常数（$t_{\text{setup}} = 10\text{ms}$、$t_{\text{hold}} = 10\text{ms}$、$t_{\text{release}} = 10\text{ms}$）及可调码元间距 $t_{\text{delay}}$（默认 $30\text{ms}$），总理论注入耗时 $T_{\text{total}}$ 满足：

$$T_{\text{total}}(N, \alpha) \approx 800\text{ms} + N \cdot \left( t_{\text{hold}} + t_{\text{delay}} + \alpha \cdot (t_{\text{setup}} + t_{\text{release}}) \right)$$

在默认配置（$t_{\text{delay}} = 30\text{ms}$，假设混合代码 $\alpha \approx 0.25$）下，单字符平均物理周期为 $45\text{ms}$，稳态有效吞吐量约为 **$22.2\text{ chars/sec}$**。

---

## 4. Win32 非托管互操作与硬件扫描码合成引擎

### 4.1 `user32.dll` 符号绑定矩阵

| 非托管 API 符号 | 调用约定 / 字符集 | 核心参数与掩码规范 | 系统架构职责 |
| :--- | :--- | :--- | :--- |
| `keybd_event` | `StdCall` | `bVk`, `bScan`, `dwFlags (0 / 2)`, `dwExtraInfo` | 向 Win32 原始输入队列注入合成的按键按下（`0x0000`）与释放（`0x0002`）硬件级事件 |
| `MapVirtualKey` | `StdCall` | `uMapType = 0` (`MAPVK_VK_TO_VSC`) | 将虚拟键码实时转译为底层硬件扫描码，确保 VirtualBox/QEMU 的模拟控制器正确解析通断码（Make/Break Code） |
| `VkKeyScan` | `CharSet.Unicode` | `char c` | 基于当前线程激活的键盘布局反向检索物理按键组合 |
| `GetAsyncKeyState` | `StdCall` | `vKey = 0x01` (`VK_LBUTTON`), 掩码 `0x8000` | 异步读取物理鼠标左键实时硬件电平，驱动 HITL 状态机 |
| `GetKeyState` | `StdCall` | `nVirtKey = 0x14` (`VK_CAPITAL`), 掩码 `0x0001` | 提取宿主机 Caps Lock 切换锁存位，实现大小写状态解耦 |
| `GetForegroundWindow` | `StdCall` | 返回值 `IntPtr (HWND)` | 提取当前系统最高 Z-Order 焦点窗口句柄，作为看门狗基准锚点 |

### 4.2 虚拟控制器防溢流时序整形波形

VirtualBox 模拟的 i8042 PS/2 控制器与 QEMU 模拟的 USB-HID 队列在处理极高频率中断突发时，若缺乏波形间隔，极易发生 Ring-Buffer 溢流丢帧（Dropped Scancodes）或修饰键竞争（Modifier Race Condition，导致 `!` 退化为 `1`）。为此，引擎强制输出以下确定性矩形波包络：

```text
时间轴 (t) ───►

Shift (0x10)  :  _____[DOWN]──────(10ms)────────────────────────────────(10ms)──────[UP]_____
                       │                                                             ▲
                       ▼                                                             │
Target (VK)   :  _________________[DOWN]────(10ms)────[UP]___________________________┴──(30ms)──► [Next]
                                    │                   ▲
                                    └─ 硬件扫描码通断周期 ─┘
```

---

## 5. 故障安全机制与连续时空完整性监控

### 5.1 连续焦点看门狗（Fail-Closed Focus Watchdog）
在 `[S5]` 循环体每次合成扫描码之前，引擎严格执行一次原子级空间校验：

```powershell
if ([W.K]::GetForegroundWindow() -ne $win) { ...; exit }
```

该不变式（Invariant）确保了**绝对的故障安全（Fail-Closed）语义**：只要发生操作员主动切换窗口、系统 UAC 弹窗抢占焦点、即时通讯软件通知弹出或快捷键释放虚拟机捕获，转导器将在 $\le 1$ 个码元边界（$< 60\text{ms}$）内瞬间熔断，防止命令片段或敏感口令外泄至宿主机其他活动窗口。

### 5.2 载荷预处理、预检截断与遥测报告
- **行尾规范化**：统一执行 `CRLF (\r\n) -> LF (\n)` 折叠，避免 Windows 剪贴板格式向 Linux/BSD 客户机注入多余回车信号；`\n` 映射为 `0x0D (VK_RETURN)`，`\t` 映射为 `0x09 (VK_TAB)`。
- **150 字符前置审计**：超过 150 字符的载荷自动折叠摘要并附加总字符数统计，结合 `Popup` 标志位 `65 (MB_OKCANCEL | MB_ICONINFORMATION)` 与 `4096 (MB_SYSTEMMODAL)` 置顶强制确认。
- **非 ASCII 确定性旁路**：对于超出可打印 ASCII-95（`32..126`）的宽字符（CJK 汉字、全角符号、Emoji），引擎拒绝发送不可预测的扫描码，而是计数并安全跳过，在转导终了时输出精确的跳字遥测弹窗。

---

## 6. 异构虚拟化平台兼容性与理论外延矩阵

| 虚拟化/传输层平台 | 底层模拟输入设备 | 客户机驻留需求 | 支持度评估 | 关键释放快捷键（用于触发熔断） |
| :--- | :--- | :--- | :--- | :--- |
| **Oracle VM VirtualBox** | 模拟 PS/2 (i8042) / USB Tablet & KBD | **零需求** (无需 Guest Additions) | **原生验证支持** | `Right Ctrl` (默认 Host Key) |
| **QEMU / KVM (GTK/SDL/VNC)** | PS/2 KBD / `usb-kbd` / `virtio-keyboard` | **零需求** (无需 SPICE/QEMU Agent) | **原生验证支持** | `Ctrl + Alt + G` |
| **VMware Workstation / Player** | 模拟 PS/2 / USB HID | **零需求** (无需 VMware Tools) | **理论上完全兼容** | `Ctrl + Alt` |
| **Microsoft Hyper-V (Enhanced OFF)** | 合成 VMBus KBD / Legacy PS/2 | **零需求** | **理论上完全兼容** | `Ctrl + Alt + Left Arrow` |
| **IPMI / iDRAC / iLO / KVM-over-IP** | 远程虚拟 USB HID 复合设备 | **零需求** (支持 BIOS/BMC 阶段) | **理论上完全兼容** | 视浏览器/Java 控制台而定 |

> **说明**：引擎注入平面位于宿主机 Win32 输入队列之上，只要目标窗口接收标准窗口键盘消息（或通过 Raw Input/Hook 捕获前端按键），无需客户机侧任何协同即可工作。

---

## 7. 标准操作规程 (SOP) 与生产级故障排查手册 (Runbook)

### 7.1 标准操作规程 (Operational SOP)
1. **载荷装载**：在宿主机中将目标文本复制至剪贴板。
   > ⚠️ **自举反射警告**：切勿在剪贴板仍包含本脚本源码时执行自举，否则引擎将忠实复现自我输入（Recursive Self-Typing）。
2. **布局对齐**：将宿主机与客户机输入法均切换至 **英文（EN / US-QWERTY）**。
3. **启动引擎**：双击 `HypervisorHIDTransducer.vbs`。
4. **预检审计**：在置顶对话框中核验前 150 字符预览与总长度，确认后点击 **OK**。
5. **空间锚定**：使用鼠标左键单次点击虚拟机内部目标输入焦点，随后释放外设控制权直至序列转导完成。
6. **紧急急停**：释放虚拟机鼠标捕获后点击桌面或任务栏任意空白处即可立即触发熔断；极端情况下可通过任务管理器终止 `powershell.exe` 进程。

### 7.2 时序调优矩阵 (`$delay`)
编辑 `HypervisorHIDTransducer.vbs` 中 Stage-1 首行常数即可微调转导速率：

```powershell
$delay = 30    # ms per char. Increase to 60-100 if the VM drops chars
```

| 运行工况特征 | 推荐 `$delay` (ms) | 理论吞吐量 (cps) | 适用解释 |
| :--- | :--- | :--- | :--- |
| 本地 VT-x / AMD-V 轻负载客户机 | `20` – `30` | ~18 – 26 cps | 默认推荐基线，兼顾速度与稳定性 |
| 高 CPU 争用 / 嵌套虚拟化 (Nested VM) | `60` – `80` | ~9 – 13 cps | 防止客户机中断响应延迟导致吞字 |
| 远程 VNC / 跨广域网 SPICE 转发 | `100` – `150` | ~5 – 8 cps | 匹配网络帧率与输入缓冲区刷新周期 |

### 7.3 故障排查矩阵 (Troubleshooting Runbook)

| 故障现象 | 根本原因分析 (Root Cause) | 标准化处置方案 |
| :--- | :--- | :--- |
| 点击虚拟机后完全无字符输入 | **Win32 UIPI 特权隔离**：目标虚拟机进程以管理员身份运行，高完整性级别进程拦截了普通权限进程发出的 `keybd_event` | 以“管理员身份”权限宿主环境运行 `HypervisorHIDTransducer.vbs` |
| 符号错乱（如 `:` 变为 `;` 或 `/` 丢失） | 宿主机或客户机处于非美式键盘布局、中文 IME 激活状态，或 `$delay` 过低引起修饰键竞争 | 将双端切换至纯英文 US-QWERTY 布局；适当上调 `$delay` 至 `60` |
| 代码粘贴后缩进逐行雪崩式递增 | 客户机交互式编辑器（如 Vim / Nano / IDE）开启了 `Auto-Indent` 与括号自动补全 | 注入前在 Vim 中执行 `:set paste` 关闭自动缩进 |
| 弹窗提示跳过了部分字符 | 载荷中包含中文汉字、全角标点或制表符以外的控制字符 | 物理键盘扫描码集仅覆盖 ASCII-95，非 ASCII 字符请改用 Base64 编码后转导 |

---

## 8. 安全审计、威胁模型与权限隔离边界

- **绝对离线与零外联特征**：源码全生命周期不包含任何网络套接字（Socket）、WinHTTP、BITS 或 DNS 解析指令，可在严格断网的涉密物理隔离环境（SCIF）中直接审计部署。
- **瞬态文件无敏原则**：落盘至 `%TEMP%\vm_type.ps1` 的文件仅包含静态执行引擎逻辑；**剪贴板明文载荷仅瞬态驻留于 PowerShell 托管堆内存中，绝不写入任何持久性磁盘介质**。
- **最小策略越权**：`-ExecutionPolicy Bypass` 仅作用于本次瞬态子进程的内存作用域，不修改宿主机 `HKLM` / `HKCU` 注册表安全策略基线。
- **视觉肩窥提示**：Pre-Flight 审计窗口出于防误操作安全考量，会明文回显前 150 字符内容；在公共场所注入高敏感凭证（如 Root 口令、私钥）时，请确保物理视觉环境安全。
- **非幂等执行风险**：换行符 `\n` 将触发物理 `Enter (0x0D)` 动作；向交互式 Shell 注入多行脚本将引发即刻逐行执行，请务必在 Pre-Flight 阶段核验载荷安全性。
