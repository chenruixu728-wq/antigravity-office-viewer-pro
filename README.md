# Antigravity Office Viewer Pro

**简体中文** · [English](README.en.md)

在 **Google Antigravity 2.x** 桌面端右侧预览区直接**预览 + 编辑** Word（`.docx`）、Excel（`.xlsx` / `.csv`）与 PowerPoint（`.pptx`）文档的增强工具。

> **免 DLL 注入版**：无需复制 `winmm.dll`，不修改 `Antigravity.exe`，仅通过本地 CDP 调试端口与 `127.0.0.1` 随机 Token 鉴权服务挂载，零杀毒误报。

---

## 效果预览

| Word · `.docx` | Excel · `.xlsx` | PowerPoint · `.pptx` |
| :---: | :---: | :---: |
| [![Word 预览](screenshots/word_preview.png)](screenshots/word_preview.png) | [![Excel 预览](screenshots/excel_preview.png)](screenshots/excel_preview.png) | [![PPT 预览](screenshots/ppt_preview.png)](screenshots/ppt_preview.png) |

---

## 核心特性

- **点击即预览**：直接点击聊天中 AI 生成的 `.docx` / `.pptx` / `.xlsx` 链接，在右侧原位渲染，彻底告别「此文件类型不支持预览」。
- **初始自适应铺满 + 拖拽自动适配**：打开 Word / PPT 时自动铺满右侧窗口；拖动中间分割线调整窗口宽度时自动重新适配。
- **`Ctrl + 滚轮` 沿中轴线平滑缩放**：
  - `Ctrl + 滚轮上/下`：40% ～ 300% 平滑缩放，横向锁定中轴线居中、纵向保留当前阅读位置；
  - `Ctrl + +` / `Ctrl + -` / `Ctrl + 0`：快捷缩放与一键自适应铺满；
  - 单击右下角缩放百分比气泡可在 **适应宽度 / 100% / 125%** 间循环切换。
- **Word / Excel 原位在线编辑 + 原子保存**：
  - 默认清爽阅读模式；点击底部半透明浮条的 **「✏️ 编辑」** 即可直接编辑（支持 `Ctrl + Z` 撤销、`Ctrl + Y` 重做、格式化工具栏）；
  - 按 **`Ctrl + S`** 或点击 **「保存」** 原子写回原文件，安全不损坏文档。
- **AI 修改自动热刷新（Live Reload）**：
  - 后台每 2 秒轻量检测文件变更，当 AI 在左侧修改文档时，右侧预览自动刷新并恢复原滚动位置（编辑模式有未保存内容时会自动提醒防覆盖）。
- **一键外部打开 & 文件夹定位**：
  - **「外部打开 / 用 PPT/WPS 编辑」**：直接用系统默认 Word / PPT / WPS 打开；
  - **「📂 定位」**：一键在 Windows 文件资源管理器中精准选中该文件并置顶弹出，方便拖进微信或网页发送。

---

## 环境要求

- **Windows 10 / 11 (x64)**
- **Node.js 22+**（零第三方依赖，无需 `npm install`，直接复用 Node 内置 WebSocket）
- Antigravity 启动参数包含 `--remote-debugging-port=0 --remote-debugging-address=127.0.0.1`（安装脚本可自动为你生成启动脚本 `Start-Antigravity.vbs`）

---

## 快速安装（免 DLL 注入）

1. 克隆或下载本仓库：
   ```powershell
   git clone https://github.com/chenruixu728-wq/antigravity-office-viewer-pro.git
   cd antigravity-office-viewer-pro
   ```
2. 双击运行 **`start.bat`**（或在 PowerShell 执行 `.\install.ps1`）：
   - 自动定位你的 Antigravity 安装目录（支持 `%LOCALAPPDATA%\Programs\antigravity` 及自定义路径如 `D:\Antigravity`）；
   - 将服务部署到 `<Antigravity目录>\office-viewer\`（**不写入任何 DLL**）；
   - 自动在 `Start-Antigravity.vbs` 中加入随 Antigravity 自启命令，并立即在后台拉起独立守护进程。

### 常用管理命令

```powershell
# 查看运行状态与挂载页数
node "<Antigravity目录>\office-viewer\index.js" --status

# 停止后台服务
node "<Antigravity目录>\office-viewer\index.js" --stop
```

### 卸载

1. 运行 `node "<Antigravity目录>\office-viewer\index.js" --stop`；
2. 删除 `<Antigravity目录>\office-viewer\` 文件夹，并移除 `Start-Antigravity.vbs` 中的启动行即可。

---

## 致谢与许可

- 本项目基于 [**Artriai/antigravity-office-viewer**](https://github.com/Artriai/antigravity-office-viewer)（MIT License）二次增强开发，在此基础上新增了免 DLL 独立守护部署、初始自适应铺满、窗口拖拽适配、`Ctrl + 滚轮` 中轴线缩放、Word/Excel 原位编辑与原子保存、AI 改动自动热刷新、外部打开及资源管理器置顶定位等功能。
- 内置文档渲染引擎资源源自 [**cweijan/vscode-office**](https://github.com/cweijan/vscode-office)，感谢上游作者与社区贡献者。
- 开源协议：**MIT License**
