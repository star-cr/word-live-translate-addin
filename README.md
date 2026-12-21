# Word 实时双语同步翻译插件 (Office.js Add-in)

在 Microsoft Word（Windows / macOS / 网页版）中实现：
1. 选中中文段落 → 一键翻译成英文并自动插入到**下一段**；
2. 用 Word 原生 **内容控件（Content Control）** 将中英文段落绑定；
3. 修改中文段落并停顿（默认 1.2 秒）后，自动调用大模型结合「原中文 + 新中文 + 原英文」做**最小化增量修改**，原地更新下一段英文，不移动光标、不覆盖你手动润色过的其他英文。

- **线上地址**：`https://star-cr.github.io/word-live-translate-addin/taskpane.html`
- **插件清单（manifest.xml）**：`https://star-cr.github.io/word-live-translate-addin/manifest.xml`

---

## 一键安装到 Word（免装 Node.js，永久生效）

### Windows 桌面版 Word
1. 下载 [`installers/install-windows.bat`](installers/install-windows.bat) 并双击运行；
2. 完全关闭并重新打开 Word，新建文档后在顶部「开始」选项卡右侧即可看到 **实时翻译** 按钮。

### macOS 桌面版 Word
1. 下载 [`installers/install-mac.command`](installers/install-mac.command)；
2. 首次运行若提示权限，在终端执行 `chmod +x install-mac.command` 后双击运行；
3. 完全退出（`Cmd+Q`）并重新打开 Word，在「开始」选项卡或「插入 → 加载项 → 我的加载项」中即可看到 **实时双语同步翻译**。

### Word 网页版（无需任何脚本）
打开 [Word Online](https://word.cloud.microsoft/) → **加载项（Add-ins）** → **更多加载项** → **上传我的加载项** → 上传本项目的 `manifest.xml`。

---

## 首次使用配置
1. 在 Word 中点击 **实时翻译** 打开侧边栏；
2. 在「翻译模型设置」中选择服务商（DeepSeek / OpenAI / Gemini / 通义千问 / 本地 Ollama 等），填入自己的 API Key 并保存（仅保存在本地，不经过任何第三方服务器）；
3. 将光标放到中文段落中，点击 **✨ 翻译当前段落并绑定** 即可开始体验实时联动。
