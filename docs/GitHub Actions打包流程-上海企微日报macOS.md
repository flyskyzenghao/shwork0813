# 上海企微日报小工具：GitHub Actions 打包 macOS 程序

本工具是 Python + Tkinter + openpyxl 程序。Windows 电脑不能直接生成 macOS 可运行程序，因此使用 GitHub Actions 的 macOS 云端机器构建 `.app`。

> 安全提示：不要把 GitHub 密码、PAT 或 SSH 私钥发到聊天、脚本或 remote URL 中。GitHub 已不支持使用账号密码进行 Git push。建议立即修改曾经暴露过的密码，并在本机使用 GitHub CLI 登录。

## 一、准备 GitHub 仓库

在 GitHub 新建一个仓库，将以下内容放到仓库中：

```text
work/
  上海企微日报小工具.py
.github/
  workflows/
    build-macos.yml
```

本次交付的 `build-macos.yml` 已经按当前 Python 工具改写，不需要 Go、Node.js 或 Wails。

## 二、提交代码

推荐先在本机登录 GitHub CLI：

```bash
gh auth login
gh auth status
```

也可以使用 GitHub Desktop 完成登录和推送。

在项目根目录执行：

```bash
git init
git add work/上海企微日报小工具.py .github/workflows/build-macos.yml
git commit -m "build macOS app with GitHub Actions"
git branch -M main
git remote add origin https://github.com/你的用户名/你的仓库名.git
git push -u origin main
```

如果仓库已经存在，只需要：

```bash
git add .
git commit -m "update macOS build workflow"
git push
```

## 三、运行构建

提交后 GitHub 会自动运行：

1. 打开仓库的 **Actions**。
2. 选择 **Build macOS App**。
3. 等待任务显示绿色勾选。
4. 打开该次运行记录，在底部 **Artifacts** 下载 `shanghai-qywx-daily-tool-macOS`。

也可以手动运行：

1. 进入 **Actions** → **Build macOS App**。
2. 点击 **Run workflow**。
3. 选择 `main` 分支并确认运行。

下载后解压，会得到：

```text
shanghai-qywx-daily-tool.app
```

## 四、macOS 首次打开

未签名的 `.app` 可能被 Gatekeeper 拦截。推荐：

1. 右键 `shanghai-qywx-daily-tool.app`。
2. 点击 **打开**。
3. 在确认弹窗中再次点击 **打开**。

如果仍被拦截，可在 **系统设置 → 隐私与安全性** 中允许打开。

命令行方式（仅针对你信任的构建产物）：

```bash
xattr -dr com.apple.quarantine "shanghai-qywx-daily-tool.app"
open "shanghai-qywx-daily-tool.app"
```

## 五、使用方式

打开程序后选择四份 Excel：

1. 企微日报模板
2. 企微吸粉日报
3. 企微通报数据清单
4. 企微受理台订单清单

点击 **生成日报**。输出文件会保存到日报模板所在文件夹，原始文件不会被修改。

## 六、常见问题

### `Tkinter OK` 检查失败

GitHub Actions 使用 `macos-latest` 和 Python 3.12。若未来 runner 镜像变更导致 Tkinter 缺失，可将 workflow 的 Python 步骤改为使用 python.org 的 macOS 安装包，或在本机安装带 Tk 的 Python。

### 下载后提示应用已损坏

通常是 Gatekeeper 对未签名应用的提示。先右键选择 **打开**；仍无法打开时执行：

```bash
xattr -dr com.apple.quarantine "上海企微日报小工具.app"
```

### 能否分发给其他 Mac 用户

当前 workflow 生成的是未签名 `.app`，适合内部使用和测试。正式对外分发需要 Apple Developer 证书、代码签名和公证（notarization）。

## 七、更新流程

修改 `work/上海企微日报小工具.py` 后重新提交：

```bash
git add work/上海企微日报小工具.py
git commit -m "update report tool"
git push
```

GitHub Actions 会自动生成新的 macOS artifact。
