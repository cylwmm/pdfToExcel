# 生育津贴回执 PDF → Excel · Windows 使用说明

把《广州市职工生育保险待遇申报受理回执》PDF 的首页字段提取成 Excel。
**一个 PDF 生成一个 Excel 文件，文件名和 PDF 一样。**

---

## 一、先选一种用法

| 你的情况 | 用哪种 |
| --- | --- |
| 只想用，不想装开发环境 | **方式 A：用打好的 exe**（下方「二」） |
| 机器上要能自己打包 / 改代码 | **方式 B：源码运行或自己打包**（下方「三」） |

两种方式功能完全一样。

---

## 二、方式 A：使用 exe（推荐给最终用户）

### 拿去就能用的文件

**不用自己打包，直接下载成品：**

https://github.com/cylwmm/pdfToExcel/releases/download/v1.0.1/shengyujintie-huidan-extractor-windows.zip

（约 113 MB。已在 Windows 上构建并验证：`PE32+ executable (GUI) x86-64`，自检 9 项全部通过。）

窗口可以随意缩放：**窗口较矮时整页可滚动**（鼠标滚轮或右侧滚动条），
「开始转换」按钮不会被挤出可视区。

下载后解压，得到两个文件：

```
生育津贴回执提取.exe      119 MB   ← 双击这个
使用说明_Windows.md
```

把 **`生育津贴回执提取.exe`** 复制到 Windows 任意位置（例如 `D:\工具\`）双击即可。
**不需要装 Python、不需要联网。**

版本页面：https://github.com/cylwmm/pdfToExcel/releases/tag/v1.0.1

如果你想自己重新构建，产物同样是**一个 exe 文件**：

```
dist\生育津贴回执提取.exe
```

1. 把这**一个 exe 文件**复制到任意位置（例如 `D:\工具\`）。
2. **双击运行**。首次启动约 3～5 秒（此时把内置文件解包到
   `%LOCALAPPDATA%\生育津贴回执提取\<版本>\`，一次性开销约 0.3 秒），
   之后每次启动约 3 秒，**不会重复解包**。
3. 不需要联网、不需要装 Python、不需要装 Office。

> **只需拷这一个 exe。** 没有额外文件夹、没有 DLL 要一起带。
> 想发给别人直接发这一个文件即可（约 92 MB）。

### 下载时被浏览器或 Windows 拦了？正常

**Chrome / Edge 拦截下载**

exe 没有购买代码签名证书，Chrome 的 Safe Browsing 会把它标为危险文件。三种应对方式，任选其一：

1. **直接下 exe，不要下 zip** —— Release 里提供了 exe 本体
   （`shengyujintie-huidan-extractor-windows.exe`）。直接下 exe 只需点
   「保留（Keep）」，比「zip 里套 exe」少一步拦截。

2. 下载被拦时，在 Chrome 的下载列表里点 **「保留」**；如果被直接阻止，
   打开 `chrome://downloads` 找到该文件点「保留危险文件」。

3. 换用 **Edge**、**Firefox** 或系统自带的下载工具（如迅雷、IDM），
   这些对未签名 exe 的拦截更宽松。

**核对文件完整性**（可选，确认下载没被篡改）

Release 里附带 `SHA256.txt`。下载后在 PowerShell 执行：

```powershell
Get-FileHash .\shengyujintie-huidan-extractor-windows.exe -Algorithm SHA256
```

把输出的哈希值与 `SHA256.txt` 里的值对比，一致即可放心运行。

**双击运行时的 SmartScreen 提示**

Windows 会提示「已保护你的电脑」：

→ 点 **「更多信息」** → **「仍要运行」**。

如果公司电脑有杀毒软件拦截，把该 exe 加入白名单即可（程序全程离线，
不联网、不上传任何数据，源码全部公开在仓库里）。

### 怎么用（三步）

1. **把 PDF 拖进窗口上方虚线框**（也可以点虚线框选择文件，或点「添加文件夹」批量加整个目录）。
   - 支持一次拖入很多个，1000 份也没问题。
   - 重复的文件、非 PDF 文件会自动忽略。
2. **确认输出文件夹**（默认在桌面 `生育津贴回执_excel`），需要改就点「选择…」。
3. 点 **「开始转换」**。

转换过程中：

- 进度条 + `已完成/总数` + 剩余时间估算。
- 每个文件的状态逐行显示：灰=排队、蓝=处理中、绿=完成、红=失败。
- 想中断点 **「取消」**：已经处理完的会保留，正在处理的会跑完再停。

结束后弹窗汇总成功/失败数量，点 **「打开输出 Excel」** 直接打开汇总表。

### 输出长什么样

**不管你传了多少个 PDF，最后只有一个 Excel：`生育津贴回执汇总.xlsx`。**

里面是一张表：第一行是表头，之后**一行对应一个 PDF**。

```
        A          B      C                    D          ...   P
行 1  身份证号码 | 姓名 | 受理号(穗好办查询) | 单位名称 | ... | 合计   ← 表头（浅蓝底，冻结）
行 2  第 1 个 PDF 的数据
行 3  第 2 个 PDF 的数据
...
```

16 列依次是：

| 列 | 字段 |
| --- | --- |
| A | 身份证号码 |
| B | 姓名 |
| C | 受理号(穗好办查询) |
| D | 单位名称 |
| E | 生育/手术时间 |
| F | 计发基数 |
| G | 假期天数 |
| H | 待遇类型 |
| I~O | 生育/手术当月、第二月 … 第七月 |
| P | 合计 |

- **行序与文件顺序一致**：拖入/选择的顺序，或按文件名排序。
- 金额和天数写成数字（可直接求和、排序）；身份证号、受理号、日期写成文本（不会变成科学计数法或日期）。
- 首行已冻结并且开了筛选，点表头的小箭头就能按姓名、受理号筛。
- 取不到的字段留空，程序不会编造。

**关于覆盖**：如果你指定的输出文件名已存在，会**直接覆盖**它。
想保留上一版就先改个名字（点「另存为…」）。

---

## 三、方式 B：自己打包 exe（需要一台 Windows + Python）

> **重要：exe 必须在 Windows 上打包。** PyInstaller 不支持跨系统编译，
> 在 macOS / Linux 上打不出 Windows 的 exe。

### 环境要求

- Windows 10 / 11（64 位）
- Python **3.10 及以上**（安装时勾选「Add Python to PATH」）
- 磁盘留 3 GB 空间

### 三步打包

1. 把整个项目文件夹复制到 Windows 上。
2. **双击 `build_windows.bat`**（首次会自动建虚拟环境、装依赖、装 PyInstaller，然后打包）。
3. 等 3～8 分钟，脚本会在打包后自动跑自检，看到 `SELFTEST PASS` 即成功，
   得到 **`dist\生育津贴回执提取.exe`**（单个文件，真正的 Windows 程序）。

把这一个 exe 发给别人；对方双击即可使用。

#### 没有 Windows 机器怎么办

macOS / Linux 上打包出来的**不是** Windows 的 exe（文件格式完全不同，拷过去双击无反应）。

> **本项目已走过这条路并成功**：上面那个成品就是由
> `.github/workflows/build-windows.yml` 在 windows-2025 / Python 3.12 上构建的，
> 产物经 `file` 确认为 `PE32+ executable (GUI) x86-64`，CI 内置的自检与真实转换全部通过。
> 想自己重跑，按下面步骤操作即可。

用仓库里现成的 GitHub Actions 配置在云端构建：

1. 把项目推到 GitHub（public / private 都行）。
2. 仓库页面 → **Actions** → 左侧 **build-windows** → **Run workflow**。
3. 等 5～10 分钟，在该次运行页面底部下载 **`生育津贴回执提取-windows.zip`**。

Actions 会先打包、再自动跑 `--selftest` 和一次真实转换，只有全部通过才会产出 artifact。

### 手工命令（等价于脚本内容）

```cmd
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
pip install pyinstaller
python tools\make_selfextract.py
```

几个参数为什么必须有：

| 参数 | 原因 |
| --- | --- |
| `--collect-all rapidocr_onnxruntime` | OCR 模型文件（.onnx）不是 Python 模块，不显式收集会漏打进 exe |
| `--collect-all onnxruntime` | 同理，含 DLL |
| `--collect-all pypdfium2(_raw)` | PDF 渲染的二进制库 |
| `--hidden-import tkinterdnd2` | 拖放是动态导入的，静态分析扫不到 |
| `--windowed` | 不弹黑色命令行窗口 |
| 自解压方案 | 用 `--onedir` 打真实程序，再把目录压成 zip 附在启动器末尾。首次运行解包到 `%LOCALAPPDATA%`，之后复用 —— 比纯 `--onefile` 每次启动都解包快约 3 倍 |

### 源码直接运行（不打包）

```cmd
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

命令行批量（不开界面）：

```cmd
python main.py D:\pdfs -o D:\excel输出 -j 8
```

---

## 四、性能参考

> 下表在 **macOS（Apple M 系列 15 核）** 上实测，用来说明程序的量级与并行效果；
> Windows 机器的实际速度取决于 CPU 核数，不能直接套用这组数字。

测试方式：1000 份扫描件（最重的路径，每份都要 OCR）。

| 指标 | 结果 |
| --- | --- |
| 1000 份总耗时 | **约 9 分钟** |
| 单份平均 | 约 0.55 秒 |
| 成功 / 失败 | 1000 / 0 |
| 内存占用 | 约 1.2 GB |

Windows 上速度取决于 CPU 核数：程序默认开 `核数 - 2` 个进程（最多 12 个）。4 核机器预计比上表慢 2～3 倍（1000 份约 20～25 分钟）。

带文本层的 PDF（电子生成、不是扫描件）每份只要几十毫秒，不会走 OCR。

想调整并发：命令行用 `-j`，例如 `-j 4`。

---

## 五、打包后自检（换机器 / 打包完建议跑一次）

打好的程序支持一条自检命令，会逐项确认 OCR 引擎、PDF 渲染和拖放模块是否都正常：

```cmd
cd dist\生育津贴回执提取
生育津贴回执提取.exe --selftest D:\某个回执.pdf
```

全部通过时输出（Windows 上）：

```
frozen = True
platform        Windows AMD64  (python 3.12.x)
batch        OK   workers=12
ocr          OK   RapidOCR
pdfium       OK   pages=1
extract      OK   5/16 个字段
dnd          OK   tkinterdnd2.TkinterDnD.Tk
multiproc    OK   ok: 5/16 个字段 → 20261127144430.xlsx
processpool  OK   1 个结果, 1 个文件
SELFTEST PASS
```

`processpool` 这项会真起子进程跑一次完整转换，是判断「多进程在打包后还能不能用」的关键项。

任何一项 `FAIL` 都说明打包漏了对应依赖，把失败那一行连同报错发出来即可定位。

## 六、常见问题

**Q：程序跑不起来，怎么自查？**

先执行这条命令（会弹窗显示结果，同时写入
`%LOCALAPPDATA%\ShengYuHuiZhi\launcher.log`）：

```cmd
生育津贴回执提取.exe --check-env
```

它会逐项检查：exe 内的压缩包是否完整、解包目录是否存在、
`_internal` 及其运行时库是否齐备、主程序是否可执行、目录是否可写。

- 全部 `OK` → 环境正常，问题在别处
- 有 `FAIL` → 按那一项处理。最常见的是杀软删了 `_internal` 里的文件：
  把 `%LOCALAPPDATA%\ShengYuHuiZhi` 加入白名单，删掉该目录后重新运行
  （程序会自动重新解包）

**Q：提示 "failed to start embedded python interpreter"？**

这是 PyInstaller 打包器的引导程序（bootloader）在报错 —— 此时程序自己的代码**还没开始运行**，所以界面不会出现、日志里也不会有记录。

按可能性从高到低排查：

1. **杀毒软件拦截了 DLL**（最常见）
   360 / 火绒 / 企业杀软 / Windows Defender 的"受控文件夹访问"可能把解包出来的
   `python312.dll`、`vcruntime140.dll` 隔离了。
   → 把 `%LOCALAPPDATA%\ShengYuHuiZhi` 整个目录加入杀软白名单，删掉该目录后重新运行。

2. **所在目录没有写权限**
   程序要往 `%LOCALAPPDATA%\ShengYuHuiZhi\<版本>\` 解包。如果是受限账户、
   或 `%LOCALAPPDATA%` 被重定向到无权限位置，会失败。
   → 在 cmd 里执行 `echo %LOCALAPPDATA%` 确认路径可写。

3. **缺少 Visual C++ 运行库**
   PyInstaller 6.x 一般自带，但精简系统/Server 版可能缺。
   → 装一次 [Microsoft Visual C++ 2015-2022 可再发行包](https://aka.ms/vs/17/release/vc_redist.x64.exe)。

4. **系统是 ARM 版 Windows**
   当前发布的是 x64 程序。ARM64 版 Windows 需要 x64 模拟层，部分精简镜像没有。
   → 在 `系统信息` 里确认处理器架构。

5. **压缩包被不完整下载/解压**
   → 用 Release 里附带的 `SHA256.txt` 核对：`Get-FileHash .exe -Algorithm SHA256`

**如果以上都排除了**，请把这几项发出来，能直接定位：
- Windows 版本（`winver`）
- CPU 架构（`系统信息` → 系统类型）
- 杀软名称与版本
- `%LOCALAPPDATA%\ShengYuHuiZhi` 下有没有残留目录

**Q：双击没反应 / 闪退？**
A：先看 `%LOCALAPPDATA%\ShengYuHuiZhi\launcher.log`（新版会记录解包与启动过程）。
没有这个文件说明连 bootloader 都没跑起来，按上一条排查。

**Q：提取出来很多格子是空的？**
A：先看原件那一项是不是被打码/涂黑了。样例 PDF 里身份证号、姓名、计发基数、各月金额都被黑色涂抹，像素里没有那些数字，程序**不会编造**，只填空着可见的部分。用未脱敏的原件即可取全。

**Q：识别不准怎么办？**
A：扫描件质量是关键。要求：正放（不倾斜）、文字清晰、分辨率不低于 150dpi。红色印章压住文字会影响个别字段（回执上的「受理中心」一行）。

**Q：能处理别的版式吗？**
A：不能。程序按本回执的标签（`身份证号码`、`合计` 等）定位字段。换版式需要改 `extractor.py` 里的锚点。

**Q：多页 PDF 处理哪一页？**
A：只处理第一页。

**Q：Excel 打开后格子没有边框？**
A：边框和字体已经写进工作簿的「常规」默认样式，正常打开就有。Excel / WPS / Numbers 实测均正常。

**Q：1000 份会不会卡死？**
A：添加 1000 个文件本身只需 8 毫秒，转换在后台进程池里跑，界面全程可以操作、可以取消。
