# 硬件工具箱（HWCheck Plus）

Windows 本机硬件检测 + 驱动/BIOS 辅助 + 配件价格库 + 装机模拟器 + 预算配置生成器。
单个 Python 文件，**只使用标准库**，无需 pip 安装依赖。

![主界面](plus_ui.png)

![配件价格库](plus_catalog.png)

## 功能

- **硬件检测**：调用 PowerShell（`Get-CimInstance` / `Get-PnpDevice`）采集 CPU、主板、BIOS、内存、硬盘、显卡等信息，结果以 JSON 回传后在 tkinter 界面展示。
- **驱动 / BIOS 辅助**：检测设备驱动状态，按主板品牌跳转官方支持页；只打开网页，不自动下载、不自动刷写 BIOS。
- **配件价格库**：627 条配件参考价（CPU 49 / 主板 58 / 内存 45 / 显卡 325 / 硬盘 42 / 电源 28 / 散热器 50 / 机箱 30），支持类别、关键词、价格排序；带京东 / 淘宝 / 拼多多 / 中关村比价入口；显卡按**具体在售型号**逐条列出（雪豹、金属大师、万图师、魔龙、ROG 猛禽、名人堂 HOF、樱瞳花嫁、天启、包豪斯等），内存、硬盘、散热器同样按具体在售型号列出（银爵、天策、FURY Beast、幻锋戟、990 PRO、SN850X、AE240、FI360、PA120 SE 等），并标注品牌与系列；散热器区分风冷（真实高度）与水冷（240/360 冷排）。
- **装机模拟器**：级联联动筛选。CPU 插槽决定主板 → 主板决定 DDR4/DDR5 与板型 → 机箱板型（含 ITX）反过来限制主板，并限制显卡长度、风冷高度、冷排尺寸、电源瓦数。可关闭联动自由搭配，此时逐条报出不兼容项。
- **预算配置生成器**：按 6 种用途、预算与**显卡偏好**（`不限（均衡）` / `优先N卡` / `优先A卡` / `优先I卡` / `优先核显`）挑配件出配置单。N/A/I 按**显卡芯片阵营**归类（RTX/GTX → NVIDIA，RX → AMD，Arc → Intel），不按板卡品牌归类；「优先核显」只选带核显 CPU、显卡价按 0 计，绝不偷偷配独显。无符合偏好的方案时醒目标注回退；抬头显示偏好与实际采用阵营，总价附逐项核对行。预算不足时给出最低可行方案与超支金额。
- **本机配件比价**：对中关村在线公开报价页做低频抓取（6 小时缓存、1.2 秒间隔、6 秒超时），失败自动降级为比价入口。

## 技术点

- 标准库：`tkinter` / `ttk`、`subprocess`、`json`、`urllib`、`base64`、`datetime`、Pillow 仅用于生成 ico（不参与运行）
- PowerShell 结果用 `ConvertTo-Json` + base64 回传，避开编码与控制台窗口问题（`CREATE_NO_WINDOW`）
- 界面：ttk `clam` 主题定制蓝灰配色，深蓝表头、分组标题、状态条
- 价格数据外置到 `prices.json`，程序启动载入、点「重读价格表」可热更新；价格库、模拟器、预算生成器共用同一份数据
- 打包：PyInstaller `-F -w` 单文件，图标由 `mogen.png` 居中裁方生成

## 目录

| 文件 | 说明 |
| --- | --- |
| `plus.py` | 主程序（唯一源码） |
| `prices.json` | 可编辑价格表，改数字重启即生效 |
| `王姐装机.exe` | 打包好的单文件应用，双击运行，**必须和 `prices.json` 放同一目录** |
| `icon.ico` / `mogen.png` | 图标与原始图片 |
| `plus_ui.png` / `plus_catalog.png` | 界面截图 |
| `PRICE_AUDIT.md` | 2026-12-23 核价证据与三轮复核记录 |
| `test_gpu_preference.py` | 显卡偏好自动化测试（`py -m unittest test_gpu_preference -v`） |
| `consistency_check.py` | 数据一致性检查脚本 |
| `GIT-CHEATSHEET.md` | 往仓库加东西 / 重新打包的操作清单 |
| `_backup/<时间戳>/` | 改版前的源码、exe、价格表、README 备份 |
| `*.bak*` | 更早的备份，不参与运行 |

## 运行

```
py "D:\用户\软件\plus.py"
```

或者直接双击 `王姐装机.exe`。

## 改价

**改价**：打开 `prices.json`，按「类别 → 具体型号 → 价格」改数字即可；也可以在价格库窗口点「打开价格表改价」「联网校准参考价」。改完点预算窗口的「重读价格表并生成」立即按新价重算，**不用重新打包**。

**加新型号**：光在 `prices.json` 里加一行不会显示——型号清单由 `plus.py` 内的 `SIM_*` 表定义，json 只是按名字覆盖价格。需要改 `plus.py` 的内置表并重新打包 exe。

2026-12-23 核价口径、逐条来源链接、三轮复核结果与「待核实」清单见 `PRICE_AUDIT.md`。

## 测试

```
cd "D:/用户/软件" && py -m unittest test_gpu_preference -v && py consistency_check.py
```

## 重新打包

只在改了 `plus.py`（代码或内置型号/价格）或 `icon.ico` 时需要：

```
cd "D:/用户/软件" && py -m PyInstaller -F -w -n HWCheckPlus -i icon.ico plus.py && cp dist/HWCheckPlus.exe "王姐装机.exe" && rm -rf dist build HWCheckPlus.spec __pycache__
```

## 边界

- 内置价格是 **2026-12-23 核价的公开参考价**（京东官方导购/详情页、ZOL、IT168 页面），不是实时成交价，也不是逐 SKU 下单页核价；下单前请用比价入口核对。未取得可信来源的型号沿用旧价并在 `PRICE_AUDIT.md` 标「待核实」。
- 不自动安装 / 更新驱动，不自动刷写 BIOS，不自动下单。
- 公开报价页可能被反爬或改版挡住，此时自动降级；缓存文件为 `price_cache.json`。
- 杂牌配件不在识别范围内。
