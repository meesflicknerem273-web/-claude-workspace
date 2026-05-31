# Playwright MCP 浏览器问题——永久记录

## 最后更新时间：2026年6月1日

---

## 问题的本质

Playwright MCP（`@playwright/mcp`）在 Windows 上有个设计缺陷：

**即使你在 mcp.json 里指定了 `--executable-path`（直接告诉它浏览器在哪），它在启动浏览器时仍然用自己的内部注册表去验证"这个浏览器有没有安装过"。它不认你直接给的路径，非要在自己的系统里登记过才行。**

所以每次重启会话后，MCP 启动成功，配置正确，浏览器文件也确实存在——但一到实际操作（比如打开百度），就报"浏览器未安装"。这不是配置写错了，是 MCP 内部的验证逻辑绕不过去。

---

## 已经确认正确的配置

mcp.json 里这份配置是**正确无误的**，不要再改：

```json
{
  "mcpServers": {
    "playwright-chromium": {
      "command": "npx",
      "args": [
        "@playwright/mcp",
        "--browser", "chrome",
        "--executable-path", "C:\\Users\\58407\\AppData\\Local\\ms-playwright\\mcp-chrome-for-testing-12bebea\\chrome-win64\\chrome.exe"
      ],
      "env": {
        "PLAYWRIGHT_BROWSERS_PATH": "C:\\Users\\58407\\AppData\\Local\\ms-playwright"
      }
    }
  }
}
```

## 已验证的环境信息

- 浏览器文件确实存在：`C:\Users\58407\AppData\Local\ms-playwright\mcp-chrome-for-testing-12bebea\chrome-win64\chrome.exe`（4MB，2026年5月5日安装）
- 缓存目录：`C:\Users\58407\AppData\Local\ms-playwright`
- @playwright/mcp 支持 `--browser chrome` 和 `--executable-path` 参数（已通过 --help 验证）
- 目录名 `mcp-chrome-for-testing-12bebea` 说明这就是 @playwright/mcp 自己安装的浏览器

## 修复步骤（唯一有效的方法）

如果 MCP 报"chrome-for-testing 未安装"，运行：

```
npx @playwright/mcp install-browser chrome-for-testing
```

设置环境变量 `PLAYWRIGHT_BROWSERS_PATH=C:\Users\58407\AppData\Local\ms-playwright` 让它找到已有文件。

**注意**：运行前先检查浏览器文件是否还在（路径如上）。文件在就不要重新下载——如果命令卡住超过 30 秒，立刻终止，说明它在重新下载而不是用已有文件。

## 不要再做的事

1. ❌ 不要再改 mcp.json 的参数——配置是对的
2. ❌ 不要再 `npx playwright install chromium` —— 浏览器已经装好了
3. ❌ 不要再把 `chrome` 改回 `chromium` —— chromium 是无效值
4. ❌ 不要再怀疑是 Claude 或配置的问题——这是 Playwright MCP 自己的 bug

## 关于反爬的现实

**这是独立于 MCP 问题的另一个坎：**

BOSS 直聘、前程无忧、智联招聘等主流平台都有反爬机制：
- 检测浏览器是否被自动化程序操控（Playwright/Puppeteer 都会被识别）
- 检测请求频率和操作模式
- 弹出滑块验证码或人机验证

**Playwright MCP 和 Puppeteer 在反爬面前没有区别**——它们都是自动化工具，都会被招聘网站的反爬系统识别。修好 MCP 只代表浏览器能打开，不代表能绕过验证。

## 实际可行的工作方式

1. 用搜索 + 网页抓取收集岗位信息（不经过浏览器）
2. 用户自己在真实浏览器里登录招聘网站、完成验证
3. 我负责分析和筛选岗位

---

**Why:** 2026年6月1日花了整整一天在这个循环里（改配置→重启→报错→再改→再重启→再报错）。写这个文件就是为了下次重启不会再回到同一个循环。[[project-config]]
