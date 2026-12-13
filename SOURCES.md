# 来源与许可证

本包脚本和说明为独立实现，未复制下列项目代码，未捆绑其可执行文件。下列项目仅用于方法调研或作为运行时的外部依赖；实际依赖自身的发行包保留其许可证。

## scanny/python-pptx

- 项目：https://github.com/scanny/python-pptx
- 核验版本：`1.0.2`，commit `278b47b1dedd5b46ee84c286e77cdfb0bf4594be`。
- 许可证：MIT，Copyright (c) 2013 Steve Canny。
- 核验文件：`README.rst`、`LICENSE`、`src/pptx/api.py`、`src/pptx/slide.py`、`src/pptx/__init__.py`。
- 采用方式：作为 Python 依赖，调用真实 PPTX 读取、版式继承、占位符、原生文本/表格、备注和保存接口。缺少用户模板时不调用其内置默认模板。
- 限制：复杂 SmartArt、动画和部分 OOXML 对象不在本包重建范围内；真实渲染仍需演示软件。

## icip-cas/PPTAgent

- 项目：https://github.com/icip-cas/PPTAgent
- 核验版本：`v0.2.0`，commit `d53296bc0ddd73e81d51c523d20dd711c7f233f3`。
- 许可证：MIT，Copyright (c) 2025 ICIP-CAS。
- 核验文件：`README.md`、`LICENSE`、`pptagent/induct.py`、`pptagent/pptgen.py`、`pptagent/presentation/presentation.py`。
- 采用方式：只借鉴“参考页功能分析→大纲→版式选择→校验”的工序，另行实现固定时间、事实登记、内容取舍和高风险问答。
- 限制：不引入该项目依赖，不复制其实现，不调用动态代码执行器，不声称复现其评价结果。

## LibreOffice/core

- 项目：https://github.com/LibreOffice/core
- 源码核验点：commit `00068ba390a07c8bdd2765d34564dc274e01a996`。该点用于源码核验，不代表运行时发行版本。
- 许可证：所读 `COPYING.MPL` 为 Mozilla Public License 2.0；所读源码文件另含 Apache License 2.0 历史通知，仓库其他组件可有不同许可。
- 核验文件：`README.md`、`COPYING.MPL`、`desktop/source/app/dispatchwatcher.cxx`、`filter/source/pdf/pdfexport.cxx`。
- 采用方式：如宿主已安装 LibreOffice Impress，则通过本机 `soffice`/`libreoffice` 命令导出真实 PDF；不复制源码、不捆绑二进制。
- 限制：不同版本、字体和平台可能改变换行与版式，必须核对实际 PDF/PNG。本机未安装 LibreOffice；当前版本仅以明示的命令契约测试替身检查调用和后续 PDF→PNG 链路，未将其作为真实 LibreOffice 渲染证据。

完整开发期检索与核验记录保留在参赛工作目录的 `checks/github-references.md`，该开发记录及自测产物不属于公开 Skill 包。
