# PDF采购单位拆分工具

一个用于将多页 PDF 按页面中的 **“采购单位”** 自动分组并拆分的 Windows 小工具。

## 功能

- 选择一个多页 PDF
- 逐页识别“采购单位”
- 先扫描并预览识别结果
- 同一采购单位的页面自动合并
- 保持原始页面顺序
- 未识别页面输出到 `未识别采购单位.pdf`
- 输出 `split_summary.csv`
- 可通过 GitHub Actions 自动构建 Windows `.exe`
- Windows 用户无需安装 Python 即可运行打包后的程序

## 项目结构

```text
.
├── pdf_splitter_windows.py
├── requirements.txt
└── .github/
    └── workflows/
        └── build-windows.yml
```

## 本地运行

需要 Python 3.11 或兼容版本。

```bash
python -m pip install -r requirements.txt
python pdf_splitter_windows.py
```

## Linux 开发，自动构建 Windows EXE

本项目使用 GitHub Actions 的 `windows-latest` runner 打包 Windows 程序，因此即使你在 Linux 上开发，也不需要本地 Windows 环境。

### 1. 创建 GitHub 仓库并推送

```bash
git init
git add .
git commit -m "Initial PDF splitter"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/YOUR_REPOSITORY.git
git push -u origin main
```

### 2. 手动触发 Windows 构建

打开 GitHub 仓库：

```text
Actions
→ Build Windows EXE
→ Run workflow
```

构建完成后，在该次 Workflow 页面的 **Artifacts** 区域下载：

```text
PDF采购单位拆分工具-Windows
```

解压后得到：

```text
PDF采购单位拆分工具.exe
```

## 自动构建条件

当前 workflow 会在以下情况下自动构建：

1. 手动点击 `Run workflow`
2. `main` 分支中的以下文件发生变化：
   - `pdf_splitter_windows.py`
   - `requirements.txt`
   - `.github/workflows/build-windows.yml`
3. GitHub Release 发布时

## Windows EXE 打包参数

GitHub Actions 实际执行：

```powershell
python -m PyInstaller `
  --clean `
  --noconfirm `
  --onefile `
  --windowed `
  --name "PDF采购单位拆分工具" `
  pdf_splitter_windows.py
```

其中：

- `--onefile`：打包成单个 EXE
- `--windowed`：运行时不显示命令行黑框
- `--clean`：清理 PyInstaller 缓存
- `--noconfirm`：覆盖旧构建目录时不询问

## 输出

处理一个 PDF 后，例如：

```text
签收单_拆分结果/
├── 深圳市创赢腾达科技有限公司.pdf
├── 北京XXXX科技有限公司.pdf
├── 上海XXXX有限公司.pdf
├── 未识别采购单位.pdf
└── split_summary.csv
```

`split_summary.csv` 记录：

```text
Page,Purchaser,Method,HasText
1,深圳市创赢腾达科技有限公司,layout,Yes
2,深圳市创赢腾达科技有限公司,layout,Yes
...
```

## 关于扫描版 PDF

当前程序主要针对 **带文本层的 PDF**。

如果某些页面是纯扫描图片，程序会将其标记为无文本或未识别。后续可以加入 OCR 兜底，例如：

```text
PDF 页面
   │
   ├── 有文本层 → 直接提取采购单位
   │
   └── 无文本层 → OCR → 提取采购单位
```

为了避免不必要的 OCR 开销，固定格式签收单优先使用页面中“采购单位”标签附近的区域进行识别。

## 注意

如果 Windows Defender 或其他杀毒软件对 PyInstaller 单文件程序进行安全扫描，第一次启动可能比后续启动稍慢。这通常是因为单文件 EXE 需要先解包运行时文件。
