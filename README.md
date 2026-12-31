# pdf-batch-print

Windows 上的 PDF 批量打印工具。导入一堆 PDF，每页自动判定 A4 还是 A3，连续同纸型的页合并成一个作业，纸型一变就切纸盒 —— 出纸顺序与源文件完全一致，不去页、不跳页、不改原文件。

对标 Acrobat 的「按照 PDF 页面大小选择纸张来源」，但避开了它最容易卡住的那个坑。

## 为什么不用 Acrobat

Acrobat 会把 PDF 里每一页的**真实尺寸原样**报给打印机驱动。现实中同一份图纸文件里的 A4 往往不是 210.0×297.0，而是 209.8×296.9、210.06×296.93 这种带零头的尺寸，彼此差不到 1pt。驱动里没有这些规格，于是逐页请求自定义纸张，PCL 驱动直接报错，整批打不下去。

本工具反过来做：**先把每页归到最接近的标准纸（A4 / A3），再让驱动只认这两种规格**，永远不会触发自定义纸张错误。

## 纸张判定规则

| 页面长边 | 使用纸张 |
| --- | --- |
| ≤ 350 mm | A4 |
| 350 ~ 520 mm | A3 |
| > 520 mm | A3，等比缩小打印 |

不论原页是什么尺寸（A2 / A1 / A0 图纸都算），一律落到 A4 或 A3，**没有跳过这一说**。方向跟着原页走，PDF 里的 `/Rotate` 也算在内 —— 读的是旋转后的实际显示尺寸，横着看的图就打横纸。

缩小页会按落到目标纸的比例反算渲染 dpi（A0 → A3 只需约 1/3 分辨率），所以缩小页反而比原尺寸页更快，也不会因为像素太大吃内存。

## 安装

需要 64 位 Windows + Python 3.9 以上：

```bat
pip install pymupdf pywin32 numpy
```

不想装 Python 就直接用打包好的 `PDF批量打印.exe`（约 47 MB，单文件免安装）。

## 用法

### 窗口

```bat
python pdf_batch_print.py
```

也可以把 PDF 或文件夹拖到脚本/exe 图标上，窗口会打开并把文件预加载进列表。

界面里能做到：多选文件或整个文件夹（含子目录，自动按名称自然排序）、逐页预览真实尺寸与将用纸张、上下调整顺序、选打印机、200/300/400/600 dpi、彩色/双面、总进度与单文件进度、随时停止、统计与失败原因。

### 命令行

```bat
python pdf_batch_print.py 文件.pdf                  :: 默认打印机、300dpi、黑白
python pdf_batch_print.py a.pdf b.pdf               :: 多个文件，按给出的顺序
python pdf_batch_print.py D:\图纸                   :: 整个文件夹
python pdf_batch_print.py a.pdf -p "FUJIFILM Apeos C3060"
python pdf_batch_print.py a.pdf --color --duplex --dpi 400
python pdf_batch_print.py a.pdf --dry               :: 只分析不打印
```

`--dry` 适合先看一下文件里 A4/A3 分布再决定怎么打；适合放进 Windows 计划任务无人值守出纸。

## 打印是怎么实现的

不依赖 Acrobat，也不用 ShellExecute 打「默认」设置，而是直接走 Win32 GDI：

1. 用 PyMuPDF 把每页渲染成 DIB 位图；
2. 把页面分组：**连续**同纸型同方向的页合成一组（只合并相邻页，绝不对调页序）；
3. 每组用目标打印机自己的 DEVMODE 建一个 DC，只覆盖 `PaperSize` / `Orientation` / `Color` / `Duplex`，其余保持驱动默认；
4. `StartDocW` → 逐页 `StretchDIBits` → `EndDoc`。

驱动不认某些设置时会自动降级重试一次：只设纸张和方向，不动颜色与双面。若驱动连方向也不遵守，程序会自己把位图转 90° 再画，至少保证内容方向正确。

打印机是运行时枚举的，**不绑定任何型号**。只要 Windows 里装好驱动、机器有 A3 纸盒，就能用。

## 打包成单文件 exe

```bat
pip install pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --noconsole --icon app.ico ^
  --name "PDF批量打印" ^
  --exclude-module matplotlib --exclude-module pandas --exclude-module scipy ^
  --exclude-module IPython --exclude-module jedi --exclude-module parso ^
  --exclude-module PIL --exclude-module pymupdf4llm --exclude-module pytest ^
  pdf_batch_print.py
```

那串 `--exclude-module` 不是凑数的：PyMuPDF 的导入链会把 matplotlib / pandas / IPython / jedi 一起拖进来，不排掉就是 100 MB；排掉后 47 MB，启动从 12 秒降到 5 秒以内。

## 已知局限

- 打印走的是**位图渲染**，不是矢量直出。300 dpi 下五号以下细字比 Acrobat 略软，图纸线条看不出差别。
- 单文件 exe 每次启动要先解压，双击后等 2~4 秒，期间没窗口不是卡死。
- 共享打印机在切纸盒那一两秒里可能被别人插队作业。
- 只支持标准 A4/A3 两个纸盒；需要 B4、A2 等其它规格得改 `PAPER` 表。

## 首次使用建议

先拿一个 1~2 页的小 PDF 单独试一张，确认纸盒和方向都对，再上大批量。

更多细节见 [使用说明.txt](使用说明.txt)。
