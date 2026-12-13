# 依赖、来源与适用条件

## Python 依赖

- Python 3.10 及以上；仅使用标准库及以下两个第三方包。
- `python-pptx>=1.0.2,<2`：真实 PPTX 读取、母版/版式继承、原生文本与表格、备注和保存。原始项目与 MIT 许可证核验见 `SOURCES.md`；运行依赖自身的发行包保留其许可。
- `PyMuPDF>=1.24,<3`：读取真实 PDF 页数并把 PDF 页面栅格化为 PNG。若环境已有 `pdftoppm`，构建脚本可在没有 PyMuPDF 时生成 PNG；最终独立校验器直接导入 PyMuPDF，因此完整验收必须安装该依赖。

安装示例（仅在宿主允许安装依赖时执行）：

```bash
python -m pip install -r /skills/weekly-skill/requirements.txt
```

## 真实渲染器

至少需要以下一种本机演示软件：

1. Linux/macOS/Windows 上可调用的 LibreOffice Impress（`soffice` 或 `libreoffice`），以无界面方式导出 PDF；或
2. Windows 上已安装并允许自动化的 Microsoft PowerPoint，通过包内 `scripts/render_powerpoint.ps1` 以只读、无窗口方式打开 PPTX 并导出 PDF。

本题不捆绑或安装演示软件。渲染器缺失、权限受限或导出失败时，PPTX 和证据文件可以作为部分成果保留，但状态不得标为 `complete`。PNG 必须由交付 PPTX 导出的 PDF 生成，不能用另行绘制的示意图冒充真实预览。

## 输入与限制

- 必须提供真实 `.pptx` 模板或原稿；脚本不会用 `python-pptx` 内置默认模板代替。`.potx`、损坏文件及不受支持的 OOXML 对象需先由受信任的演示软件转换或修复。
- 复杂 SmartArt、动画、嵌入对象和宏不在重建范围内。输入 `.pptm` 不接受，避免宏执行和宏内容丢失。
- 脚本保留模板母版、版式、主题和页面尺寸，但不保证不同演示软件或字体环境下的换行完全一致；必须检查实际 PDF/PNG。
- 图片只来自实际材料并由代理显式提取。脚本不联网、不调用模型、不生成科学事实。
- 时间校验核对分配秒数，不等于现场语速测量；正式汇报前仍需人工试讲。
