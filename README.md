# DOCX 段落文字编辑器

一个只在**文字**上动手的小工具：打开 `.docx`，按段落改文字，保存。不重排版、不加样式、不重新生成整个文档——排版、字体、表格、图片、页码全部原样保留。

纯 Python + tkinter 实现，**不依赖任何第三方库**（不需要 pip install、不需要 Word、不需要 Office）。

![界面截图](docs/screenshot.png)

## 它能做什么

- 打开 `.docx`，把正文按段落列出来（含表格单元格里的段落）
- 选中任意一段，在右侧编辑框里直接改字，改完保存
- 段落列表标记已修改的段（`●`），提供「撤销」「还原」和一键全部还原
- 按关键词筛选段落，可隐藏空段落，长文档也不难翻
- 「另存为」输出副本，不动原文件
- 首次覆盖保存前，自动在源文件旁生成 `文件名.备份-时间戳.docx`

## 它不做什么

- 不做文字排版：字体、字号、加粗、行距、样式、表格、图片、页眉页脚都不碰
- 不支持 `.doc` 旧格式、加密文档、批注和页眉页脚的文字（只处理正文 `word/document.xml`）
- 不新增/删除段落，只改已有段落的文字

## 快速开始

**方式一：下载 exe**

到 [Releases](https://github.com/RuyNol/docx-paragraph-editor/releases) 下载 `DocxParagraphEditor.exe`，双击即用；也可以把 `.docx` 直接拖到 exe 上。

**方式二：源码运行**（需要 Python 3.10+，且自带 tkinter 的完整版 Python）

```powershell
python docx_editor.py
python docx_editor.py "D:\论文\开题报告.docx"   # 直接打开某个文件
```

## 操作说明

1. 点「打开」选文件（或 Ctrl+O）
2. 左侧点一段 → 右侧显示该段文字；下面是只读的原文对照
3. 直接改右侧文字 → 切到下一段时自动记录（状态栏"已修改 N 段"会变）
4. Ctrl+S 保存（会先备份原文件）；想留原件就点「另存为」

快捷键：`Ctrl+O` 打开、`Ctrl+S` 保存、`Ctrl+F` 定位筛选框、`Ctrl+Z` 撤销上一次改动。

## 为什么不用 python-docx 直接 `paragraph.text = "新文字"`

因为 Word 存文字的方式很碎。一段「海绵城市雨水控制利用」在 XML 里常常长这样：

```xml
<w:p>
  <w:r><w:rPr><w:b/></w:rPr><w:t>海绵</w:t></w:r>
  <w:r><w:t>城市雨水</w:t></w:r>
  <w:r><w:rPr><w:i/></w:rPr><w:t>控制利用</w:t></w:r>
</w:p>
```

一段话被切成多个 run（`<w:r><w:t>`），每个 run 各带自己的格式。对 XML 做整串替换必然漏改，因为「海绵城市」这四个字在文件里根本不存在连续的字符串。

这个工具的做法：

1. **按段落拼句子**：把该段所有 `<w:t>` 的内容反转义后拼成完整文字，作为你在界面上看到和编辑的内容。
2. **前缀/后缀最小差异**：改完先算新旧文字的公共前缀和公共后缀，只把中间真正变化的那一小段落到第一个受影响的 run 上。这样"改两个字"不会破坏整段的加粗/斜体。
3. **字节级回写**：用 `expat` 精确取出每个 `<w:p>` 在文件中的**字节**区间，只替换被改动的那几段，其余字节一个都不动，也不重排命名空间（避免整份 XML 重新序列化后 Word 报"内容有问题"）。
4. **重新打包 zip**：`[Content_Types].xml`、样式、图片等部件按原始条目逐个拷回，压缩方式与时间戳保持不变。

## 已知限制

- 段内局部格式（比如一句话中间几个字加粗）在改动该段文字后，可能合并成同一种格式——这是"按段落整体编辑"的代价，换来的是不会改错字。
- 文本框里的嵌套段落会被并入外层段落处理。
- 文档若被 Word 占用，保存会提示先关闭 Word。
- XML 损坏的文档会直接拒绝打开，避免写坏原文件。
- PyInstaller 打的单文件 exe 可能被杀毒软件误报（打包工具的常见现象），不放心可以直接用源码跑。

## 目录结构

```
docx_editor.py       图形界面入口（tkinter）
docx_core.py         核心：段落扫描、文字重写、docx 读写
tests/test_core.py   核心逻辑单元测试（用自造的最小 docx 包）
tests/test_gui_smoke.py  界面流程冒烟测试（不点鼠标跑完整流程）
build_exe.ps1        打包成单文件 exe
docs/screenshot.png  界面截图
```

## 开发与测试

```powershell
python -m unittest discover -s tests -t . -v
```

15 个用例覆盖：跨 run 改字、删除、空段落写入、特殊字符转义、空白保留、非正文部件字节级不变、保存后重新读取、另存为、损坏文件拒绝、界面全流程。

## 打包 exe

```powershell
powershell -ExecutionPolicy Bypass -File build_exe.ps1
# 输出 dist/DocxParagraphEditor.exe
```

打包需要**完整版 Python**（带 Tcl/Tk）。某些精简版/嵌入式 Python 会缺 `tcl8.6` 目录，打包出来的 exe 会起不来，遇到时换官方安装包即可。

## License

MIT
