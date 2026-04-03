# Cookie 配置指南

本 Skill 通过 Playwright 无头浏览器操作企微文档，需要用户的登录 Cookie 来鉴权。

---

## 1. 安装依赖

### 系统依赖（Linux 无桌面环境）

**TencentOS / CentOS / RHEL：**
```bash
dnf install -y xorg-x11-server-Xvfb xclip
```

**Ubuntu / Debian：**
```bash
apt install -y xvfb xclip
```

### Python 依赖

```bash
pip3 install playwright
python3 -m playwright install chromium
```

---

## 2. 获取 Cookie

企微文档需要登录态才能访问。Cookie 从你的**已登录浏览器**中导出。

### 操作步骤

1. 在电脑浏览器中打开 `https://doc.weixin.qq.com/`，确保已登录
2. 打开开发者工具（F12）→ **Network** 标签
3. 刷新页面，找到任意 `doc.weixin.qq.com` 的请求
4. 右键点击 → **Copy → Copy as cURL**
5. 将 cURL 命令发给 Knot，说「帮我更新企微文档 Cookie」

Knot 会自动解析并保存 Cookie 到 `~/.wecom-doc-cookies.json`。

### 手动保存

也可以用浏览器扩展（如 Cookie Editor）导出 JSON 格式的 Cookie，保存到：

```
~/.wecom-doc-cookies.json
```

文件权限建议设为 600：`chmod 600 ~/.wecom-doc-cookies.json`

---

## 3. Cookie 有效期

Cookie 通常有效期为 **7~30 天**。过期后脚本会报错（退出码 2），重新执行上述步骤即可。
