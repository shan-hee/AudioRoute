# AudioRoute

轻量级 Windows 音频路由与音量管理工具，基于 WinUI 3 构建。以系统托盘面板的形式运行，提供系统主音量与按应用的音频设备路由、独立音量/静音控制。

## 功能特性

- **系统主音量控制** — 托盘图标实时反映主音量与静音状态，面板顶部可直接调节主音量与静音
- **按应用音频路由** — 为每个应用独立指定播放（输出）与录音（输入）设备，支持未开麦前预先配置输入路由
- **独立音量与静音** — 按应用单独调节音量百分比与原生 WASAPI 静音状态（保留原滑块位置）
- **按设备记忆音量** — 应用切换输出/输入设备后，各设备的音量与静音状态互不覆盖，切回时自动恢复
- **系统托盘常驻** — 左键点击唤出/收起面板，悬停滚轮增减主音量（±2%），中键切换主静音，右键打开菜单（主页 / 开机自启 / 查看日志 / 退出）
- **实时会话监听** — 基于 CoreAudio 事件实时响应音量、设备与会话变化，面板隐藏时近乎零开销

## 使用方式

```powershell
AudioRoute.exe
```

- 启动后自动弹出面板，停靠在系统托盘所在边缘（支持 DPI 缩放）
- 按 `Esc` 或点击面板外部区域隐藏到托盘
- 左键点击托盘图标重新打开面板
- 右键点击托盘图标打开菜单（主页 / 开机自启 / 查看日志 / 退出）

## 运行要求

- Windows 10 1809 (Build 17763) 或更高版本
- .NET 8 运行时与 Windows App SDK 1.8 Runtime

## 构建与测试

```powershell
# 构建 Release
dotnet build AudioRoute.csproj -c Release

# 运行单元测试
dotnet test AudioRoute.Tests/AudioRoute.Tests.csproj -c Release

# 本地打包压缩包与 SHA256（输出至 artifacts/release/）
.\scripts\Update-ReleasePayload.ps1
```

- 本地源码构建需要 .NET 8 SDK
- 构建版本号统一读取仓库根目录的 `VERSION`（`major.minor.patch` 格式）
- 推送 `VERSION` 变更到 `main` 分支后，GitHub Actions 会自动运行测试、编译并发布 GitHub Release

## 项目结构

```text
AudioRoute/
├── App.xaml(.cs)                    # 应用入口与单实例管理
├── Audio/                           # CoreAudio 音频引擎与状态协调
│   ├── AudioPolicy.cs               # 调用 Windows 内部 AudioPolicyConfig COM 接口
│   ├── AudioSessionService.cs       # 音频会话枚举、聚合与音量/静音回退控制
│   ├── AudioChangeMonitor.cs        # 设备与会话实时事件监听器
│   ├── DeviceHelper.cs              # 音频设备枚举（IMMDeviceEnumerator COM）
│   ├── MasterVolumeService.cs       # 主音量/静音原生 COM 访问
│   ├── MixerModels.cs               # 会话与事件数据模型
│   ├── MixerSnapshotService.cs      # 面板快照合并、设备状态记忆与不可变状态更新
│   ├── MixerSnapshotService.Capture.cs # 系统设备与活跃会话采集入口
│   └── SessionVolumeCommitQueue.cs  # 主音量与应用音量合并提交队列
├── Tray/                            # 系统托盘管理
│   ├── ShellNotifyIconHost.cs       # Win32 Shell_NotifyIcon 托管与滚轮原始输入
│   ├── TrayIconManager.cs           # 托盘交互、右键菜单与重试策略
│   └── TrayVolumeIconService.cs     # 跟随系统主题/DPI 的动态音量图标
├── UI/                              # WinUI 3 界面与窗口控制
│   ├── MainWindow.xaml(.cs)         # 主面板窗口与事件协调
│   ├── MainWindow.Types.cs          # 面板停靠与延迟状态恢复模型
│   ├── MasterVolumeControl.xaml(.cs)# 主音量控制栏控件
│   ├── SessionCardControl.xaml(.cs) # 单个应用会话行控件
│   ├── PanelController.cs           # 窗口停靠定位、显示/隐藏动画与失焦管理
│   ├── PanelLayoutCalculator.cs     # 任务栏停靠边与面板坐标纯计算
│   └── AppIconService.cs            # 应用图标异步提取与缓存
├── Infrastructure/                  # 通用基础设施
│   ├── StaThreadDispatcher.cs       # 带 Win32 消息泵的 STA 线程调度器
│   ├── ExpiringCache.cs             # 带 TTL 与 LRU 淘汰的轻量缓存
│   ├── NativeMethods.cs             # Win32 P/Invoke 集中声明
│   ├── RuntimeLog.cs                # 异步批量日志与自动轮转
│   └── StartupManager.cs            # 开机自启注册表管理
├── AudioRoute.Tests/                # xUnit 单元测试项目
└── scripts/
    └── Update-ReleasePayload.ps1    # 本地测试 + 编译 + 打包脚本
```

## 依赖

- [Microsoft.WindowsAppSDK](https://www.nuget.org/packages/Microsoft.WindowsAppSDK) — WinUI 3 框架
- [NAudio.Wasapi](https://www.nuget.org/packages/NAudio.Wasapi) — WASAPI 会话监听与枚举
- [System.Drawing.Common](https://www.nuget.org/packages/System.Drawing.Common) — 托盘图标重着色与回退绘制

## 许可证

MIT
