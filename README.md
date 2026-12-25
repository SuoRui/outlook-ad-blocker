# Outlook Ad Blocker

轻量、无误杀的 Chrome 扩展（Manifest V3），专门用于屏蔽 Outlook 网页版中的各类广告与升级推广，恢复清爽的邮箱界面。

## 支持域名

- `https://outlook.live.com/*`
- `https://outlook.office.com/*`
- `https://outlook.office365.com/*`
- `https://outlook.cloud.microsoft/*`

## 主要功能

1. **邮件列表原生广告屏蔽**：通过多维特征（独立 `Ad / 广告 / Sponsored` 徽章、广告披露/隐藏按钮、广告外链及非正常会话结构）精准识别收件箱顶部伪装成邮件的广告，同时保护正常邮件不被误杀。
2. **右侧侧边栏广告移除**：检测并隐藏右侧广告栏与广告 iframe，并智能提升到外层广告栏容器以消除右侧留白。
3. **Microsoft 365 推广横幅隐藏**：隐藏“升级到 Microsoft 365 / 去广告 / Ad-free Outlook”等推广横幅和卡片。
4. **网络层广告请求拦截**：使用 Manifest V3 `declarativeNetRequest` 仅在 Outlook 域名下拦截常见广告联盟请求，不影响其他网站。
5. **非破坏性隐藏（React 安全）**：不直接 `remove()` React 托管的 DOM 节点，避免触发 Outlook SPA 渲染报错。
6. **可视化控制与调试**：支持一键开关、分项控制、实时拦截统计、**调试高亮模式**（红框标出识别到的元素），以及**自定义 CSS 选择器**。

## 安装步骤（Chrome / Edge）

1. 打开浏览器地址栏输入 `chrome://extensions/`（Edge 输入 `edge://extensions/`）。
2. 开启右上角的 **开发者模式（Developer mode）**。
3. 点击左上角的 **加载已解压的扩展程序（Load unpacked）**。
4. 选择本插件目录 `outlook-ad-blocker`。
5. 刷新已打开的 Outlook 网页即可生效。

## 排查与自定义

如果未来 Outlook 改版出现了新的广告样式：
1. 点击浏览器工具栏中的插件图标，展开 **高级与调试选项**。
2. 可开启 **调试高亮模式** 检查现有识别情况，或右键广告元素「检查」其 selector 后填入 **自定义 CSS 选择器** 并保存即可立即生效。
