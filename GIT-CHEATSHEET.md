# 往 hw-check 仓库加东西 · 操作清单

> 仓库：`https://github.com/1misaiya/hw-check` ｜ 分支：`main` ｜ 文件夹：`D:\用户\软件`

## 0. 在哪敲

双击桌面的 **Git Bash**，整段粘贴、回车。
也可以在 VS Code 里按 `Ctrl + \``（数字 1 左边的反引号）调出终端，右上角切到 **Git Bash**。

- 别粘进 `.py` 文件里，这是终端命令不是 Python 代码
- 别用 PowerShell / CMD（不认 `&&`）
- 每条命令都在 `D:/用户/软件` 下执行，所以开头统一带 `cd "D:/用户/软件" &&`

---

## 1. 三步（记住这三个词就行）

| 步骤 | 干什么 | 完成标志 |
|---|---|---|
| `git add 文件名` | 登记这次要传**哪些**文件 | 没输出 = 成功 |
| `git commit -m "说明"` | 在本地存一版档 | `[main xxxxxxx] 说明` + `N files changed` |
| `git push` | 上传到 GitHub | `main -> main` |

**一条龙（最常用，整段粘）**：

```
cd "D:/用户/软件" && git add 文件名 && git commit -m "这次干了啥" && git push
```

改多个文件就空格隔开：

```
cd "D:/用户/软件" && git add plus.py prices.json README.md "王姐装机.exe" && git commit -m "更新内存/硬盘型号与2026-12行情价" && git push
```

带中文名的文件（如 `王姐装机.exe`）要用英文双引号包住。

---

## 2. 按情形抄模板

| 情形 | 粘这条 |
|---|---|
| 改了已有文件 | `cd "D:/用户/软件" && git add plus.py && git commit -m "改了啥" && git push` |
| 新加一个文件 | `cd "D:/用户/软件" && git add 新文件名 && git commit -m "新增xxx" && git push` |
| 新加多个文件 | `cd "D:/用户/软件" && git add a.md b.png c.py && git commit -m "新增一批" && git push` |
| 只改文字说明 | `cd "D:/用户/软件" && git add README.md && git commit -m "补充文档" && git push` |
| 删掉已上传的文件 | `cd "D:/用户/软件" && git rm 文件名 && git commit -m "移除xxx" && git push` |
| 先看看改了啥 | `cd "D:/用户/软件" && git status --short` |

---

## 3. 红线：别用 `git add .`

当前文件夹里有 **11 个没被跟踪的文件**：`.bak` 备份、`prices.json.bak`、`price_cache.json`、`zengqiangban.py`、测试脚本、`icon.miora` 等。
`git add .` 会把它们一次全传上去，仓库立刻变垃圾堆。

**永远明确列文件名**，多打几个字换一个干净仓库。

---

## 4. 卡住时对照

| 现象 | 怎么办 |
|---|---|
| `remote origin already exists` | 远端已经配好了，不用管，直接 `git push` |
| 超时 / `Failed to connect` | 先测网：`curl -sS -o /dev/null -w "%{http_code}\n" --connect-timeout 5 --max-time 10 https://github.com`；出 `200` 再把**原命令重粘一次**，别改配置、别找镜像、别输账号密码到第三方站 |
| 弹浏览器要授权 | 点同意，不用输密码（GCM 已配好） |
| `nothing to commit` | 文件没改动，或忘了 `git add` |
| `non-fast-forward` / 被拒 | 先 `git pull`，再 push |
| 报仓库不存在 | 仓库名要是 `hw-check`，且网页上已建好 |

---

## 5. 网页上传（不用敲命令）

进仓库 → **Add file → Upload files** → 拖文件 → 底下填 Commit 说明 → **Commit changes**。
适合传单张图片、文档；代码和价格表改动还是命令行快。

---

## 6. 怎么确认成功

- 刷新 `https://github.com/1misaiya/hw-check`，commit 数 +1，绿格子多一格
- 开无痕窗口（`Ctrl+Shift+N`）粘同一个链接，不用登录也能打开 = 别人看到的样子
- 命令行复查：`cd "D:/用户/软件" && git log --oneline -3 && git status --short`

---

## ## 7. 改了 `plus.py` 之后：重新打包 exe

**一条龙（整段粘，Git Bash 里跑）**：

```
cd "D:/用户/软件" && py -m PyInstaller -F -w -n HWCheckPlus -i icon.ico plus.py && cp dist/HWCheckPlus.exe "王姐装机.exe" && rm -rf dist build HWCheckPlus.spec __pycache__
```

参数含义：`-F` 单文件、`-w` 无黑框控制台、`-n HWCheckPlus` 产物名、`-i icon.ico` 图标、`plus.py` 入口。
后半段是把 `dist` 里的 exe 覆盖成 `王姐装机.exe`，再清掉中间产物（`dist` / `build` / `.spec` / `__pycache__`）。

- 看到 `Build complete!` 就成功了，双击 `王姐装机.exe` 验一下
- `icon.ico` 必须和 `plus.py` 同目录，否则图标路径找不到（第一次打包就是栽在这）
- **只改 `prices.json` / README / 截图 / 清单时，不要跑这条**——价格表是外置的，exe 运行时读同目录那份
- 打包完记得回第 1 节把 `王姐装机.exe` 一起 `add / commit / push`

---

## 附：状态自查

随时可以跑：

```
cd "D:/用户/软件" && git status --short && git log --oneline -3 && git branch -vv
```

`git status` 里没有 `M`（备份文件那堆 `??` 不算）、`branch -vv` 显示本地与 `origin/main` 在同一个 commit，就是本地和线上同步了。

目录里那 11 个 `??` 文件（`.bak` 备份、`price_cache.json`、测试脚本、`icon.miora` 等）**保持未跟踪是刻意的**，别用 `git add .` 收进去。

---

_清单版本：2026-12-23 · 对应仓库 `1misaiya/hw-check`_
