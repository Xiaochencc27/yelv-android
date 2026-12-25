# 页律（YeLv）

> 面向吉首大学商学院本科毕业论文格式规范的 Android 排版工具。  
> 上传 Word 原稿，按内置 61 条规范完成排版，同时输出排版报告，并支持自定义规则和从范文生成模板。

当前版本：`2.1.0`  
当前构建：`versionCode 39` · `ASSETS_VERSION 37` · 资源参数 `v=2.1.0-r7`

## 功能

- **一键排版**：读取 `.docx` 论文原稿，按内置规范重建封面、目录、正文、图表、参考文献等版式。
- **新版封面**：按新封面模板生成封面，校徽与校名区域左对齐，信息栏采用新版列宽和分散对齐；封面**不添加顶部横线**，落款仍位于封面底部。
- **成稿下载**：排版完成后可下载 DOCX 和本地生成的 PDF。
- **排版报告**：逐条列出已应用规则、需要人工确认的检查项和内容建议；不会自动编造缺失内容。
- **内置规范**：61 条规则、11 个分类，其中 56 条可自动处理或校验；独立 `/rules` 页面展示完整规则。
- **自定义排版**：
  - 基于内置规范创建、复制、删除、导入、导出模板；
  - 模板可设为本次排版使用；
  - 支持页面、正文与标题、目录、封面、参考文献与引用、检查阈值、自定义检查清单等分组；
  - 分组可启用或停用，停用后沿用内置默认规则；
  - 模板编辑区默认折叠，点击「展开编辑」后显示完整参数。
- **页面尺寸**：页面宽度、页面高度可编辑；宽大于高时自动按横向页面排版；页边距、页眉页脚距离均可调整。
- **从范文/模板生成**：上传 `.docx` 或 `.doc` 范文，识别字体、字号、行距、缩进、页边距、页面尺寸、目录、封面表格、参考文献等格式并生成新模板；识别结果先预览再确认。
- **版式模板（第一版）**：支持导入实验报告等表格/表单类 `.docx` 或旧版 `.doc` 模板，保留表格、合并单元格、文本框、图片和页面设置；上传填好的 `.docx` 或 `.doc` 原稿后，按「实验目的、实验步骤、实验内容、实验结论」等栏目自动填充，未识别的栏目保留空白并在报告中提示。第一版只输出 DOCX，不做版式模板 PDF；原生图表按原样保留，暂不自动修改图表数据。旧版 `.doc` 会先转换为 DOCX，再由版式引擎处理，复杂文本框和图片可能有损失并给出提示。
- **页面过渡**：首页与「我的模板」使用原生平滑滚动和标题淡入；规则页、许可证页在进入、返回时统一使用短促淡入与方向位移；遵循系统/WebView 的“减少动效”设置。
- **交互反馈**：去掉 WebView 默认蓝色点击高亮，所有按钮/链接/可点击摘要统一使用短促透明度按压态；键盘聚焦保留非蓝色描边。模板编辑器的 19 个下拉框支持再次点击、点击外部、Esc 或系统返回键收起。
- **连续点击性能**：移除 WebView 不擅长的高成本背景模糊和盒阴影/滤镜/背景过渡，点击反馈只保留透明度与位移动画；不重复绑定事件，不因动效触发重排。
- **模板编辑区懒渲染**：编辑区折叠时只更新摘要，不构建约 77 KB 的参数表单；首次展开才生成字段，收起后保留已有字段，未保存修改不会因收起/展开丢失。
- **导出与下载反馈**：导出规则包完成后，提示框从“正在导出…”更新为“已导出…”；下载完成弹窗采用与软件品牌弹窗一致的圆角卡片、配色、字体和按钮样式，支持“好 / 打开”。
- **启动数据精简**：首页启动只请求规则摘要和模板摘要；完整规则参数和模板 schema 在进入规则/编辑流程时再加载，减少首屏 JSON 传输和解析。
- **字体切换优化**：模板字体选择先收起菜单再更新选中状态，只更新前后两个选项，不重建下拉项 DOM；触控选择不再强制抢回焦点，键盘选择仍保留焦点回归。
- **本地处理**：文档排版、规则识别、自定义模板、PDF 渲染均在设备本地完成，不上传到远程服务器。

## 免责声明

- 本项目为个人独立开发的学习与效率辅助工具，**不是吉首大学官方软件**，与吉首大学、各学院及教务处无隶属或合作关系。
- 内置论文规范根据公开资料和个人整理实现；学校或学院的格式要求可能调整，使用前请以所在学院最新官方要求为准。
- 本项目仅辅助处理格式，不保证成稿内容、图表、引用或格式完全准确；提交前请人工核对。因使用本项目产生的格式、学术、版权或其他问题，由使用者自行承担。
- 示例文档中的人物、企业、数据和参考文献均为虚构，仅用于展示功能，不代表真实信息。

## 使用

### 一键排版

1. 打开「页律」。
2. 在「排版工作台」选择论文原稿（支持 `.docx`）。
3. 可在「本次使用」中选择内置默认规则或已创建的自定义模板。
4. 点击「一键排版」。
5. 查看排版报告，并下载 DOCX / PDF 成稿。

### 自定义模板

进入「自定义排版」：

- **新建模板**：从内置默认复制一份；
- **复制当前**：复制选中的模板；
- **删除**：删除选中的模板（无法恢复）；
- **导入规则包**：导入之前导出的 `.json` 规则包；
- **恢复默认**：清空当前模板的覆盖参数和检查项；
- **从范文/模板生成**：从 `.docx` 或 `.doc` 识别格式并生成模板；
- **导入版式模板**：导入实验报告等表格/表单类 `.docx` 或旧版 `.doc` 模板，点选后设为本次使用；在排版工作台上传填好的 `.docx` 或 `.doc` 原稿，点击「套用版式」生成保留模板表格与封面版式的成稿。第一版仅输出 DOCX，未找到内容的栏目会保留空白并写入报告提示。

模板编辑区平时保持折叠；点击「展开编辑」后修改参数。点击「保存模板」后才会写入本地模板库。页面宽度、页面高度、页边距、字体、字号、行距等参数均可在「页面」「正文与标题」「目录」「封面」「参考文献与引用」等分组中调整。

### 从 `.doc` 生成模板

Android 端通过内置的 Apache POI HWPF 解析器读取 Word 97–2003 二进制 `.doc` 的版式，再复用现有模板识别流程。

- `.docx`：直接读取；
- `.doc`：Android 原生读取；
- 桌面/开发环境：可回退到本机 Microsoft Word 或 LibreOffice 转换；
- 加密、损坏或 Word 6/95 等特殊 `.doc` 可能无法识别，会给出提示。

## 当前支持字体

中文字体：

宋体、黑体、楷体、仿宋、微软雅黑、等线、楷体_GB2312、仿宋_GB2312、方正小标宋简体、方正楷体、方正仿宋、思源宋体、思源黑体、隶书、幼圆、华文行楷、华文楷体（正楷）、华文仿宋、华文中宋。

西文字体：

Times New Roman、Arial、Calibri、Cambria、Georgia、Verdana、Tahoma、Garamond。

说明：

- 模板生成的 DOCX 会记录所选字体名，实际显示效果取决于打开文档的 Word/WPS 及设备是否安装该字体。
- 手机端 PDF 预览使用系统已有的中文衬线/无衬线字体回退显示；应用不内置商业字体文件。
- 范文识别时，如果字体不在当前字段的支持列表中，会映射到最接近的可用字体并在预览中显示提示。

## 技术架构

- **Android 原生层**：Java + WebView + Chaquopy；
- **Python 后端**：Flask 本地服务，仅监听 `127.0.0.1`；
- **文档引擎**：`python-docx`、`lxml`、`fpdf2`、`Pillow`、`fonttools`；
- **旧版 `.doc` 模板读取**：Apache POI 3.17 的 `HWPF`/`HPSF`；
- **前端**：原生 HTML / CSS / JavaScript，由本地 Flask 服务提供；
- **最低系统**：Android 7.0（API 24），当前只打包 `arm64-v8a`。

主要版本信息：

- `versionName`: `2.1.0`
- `versionCode`: `39`
- 资源版本：`ASSETS_VERSION 37`
- Web 静态资源参数：`v=2.1.0-r7`

## 项目结构

```text
yelv-android/
├── app/
│   ├── build.gradle                     # Android、Chaquopy、POI 依赖
│   └── src/main/
│       ├── AndroidManifest.xml
│       ├── java/com/yelv/thesisformatter/
│       │   ├── MainActivity.java        # WebView、资产复制、本地后端启动、下载
│       │   └── docimport/
│       │       └── DocFormatExtractor.java  # POI HWPF .doc 版式提取
│       ├── python/
│       │   ├── android_entry.py         # Android 本地 Flask 启动入口
│       │   ├── app.py                   # HTTP 路由与任务接口
│       │   └── engine/                  # 论文解析、排版、分页、PDF、报告、规则、模板识别
│       └── assets/app/
│           ├── web/                     # 页面与静态资源
│           ├── rules/thesis_rules.json  # 61 条内置规范
│           └── samples/                 # 示例原稿、成稿、报告、预览
├── tests/
│   ├── audit_regressions.py             # 后端/引擎回归测试
│   └── audit_ui.cjs                     # Playwright 浏览器回归测试
├── build.gradle
├── settings.gradle
├── LICENSE
└── README.md
```

示例文件中的作者、学号、指导教师、英文署名和致谢对象已替换为“示例学生 / 0000000000 / 示例教师 / Sample Author”等占位信息。

## 构建

### 环境

- JDK 17
- Android SDK 35（`compileSdk 35`，`targetSdk 34`）
- Gradle 8.7（或兼容版本）
- Python 3.12

> `app/build.gradle` 中的 `buildPython("/usr/local/bin/python3")` 是当前开发环境路径；其他机器构建时请改成实际的 Python 3.12 路径。

### 构建 Release APK

```bash
cd /root/workspace/yelv-android
export JAVA_HOME=/usr/lib/jvm/java-17-openjdk-arm64
export ANDROID_HOME=/root/android-sdk
export ANDROID_SDK_ROOT=/root/android-sdk

/root/tools/gradle-8.7/bin/gradle -p /root/workspace/yelv-android assembleRelease --no-daemon
```

产物：

```text
app/build/outputs/apk/release/app-release.apk
```

构建第一次运行时会下载 Maven/Gradle 依赖和 Chaquopy 的 Python 包。Release 签名使用仓库内的 keystore；如果对外分发，请替换为自己的签名配置，不要把私钥和密码提交到公开仓库。

## 测试

### 后端/引擎回归

```bash
cd /root/workspace/yelv-android
python3 tests/audit_regressions.py
```

当前覆盖 13 组检查，包括：

- 规则包格式与控制字符校验；
- 页面尺寸/页边距/字体字号联动校验；
- 自定义模板 CRUD、导入导出、分组启停；
- `.docx`/`.doc` 模板识别与原生 DOC 适配层；
- 自定义页面长宽与横向排版；
- 示例文件隐私字段脱敏；
- 61 条规则与示例报告一致性；
- Android 版本和资源标记。

### 浏览器回归

浏览器测试需要 Node.js + Playwright，并需要先启动本地服务。开发模式可直接启动 Flask：

```bash
cd /root/workspace/yelv-android/app/src/main/python
YELV_RESOURCE_ROOT=/root/workspace/yelv-android/app/src/main/assets/app \
THESIS_RUNTIME=/tmp/yelv-dev-runtime \
python3 app.py --port 5080
```

另开终端执行：

```bash
cd /root/workspace/yelv-android
AUDIT_BASE=http://127.0.0.1:5080/ \
NODE_PATH=/path/to/playwright/node_modules \
node tests/audit_ui.cjs
```

测试覆盖首页布局、模板编辑折叠、字体下拉、分组开关、删除/复制/导入/恢复默认确认框、`/rules` 规则页、结果页、范文识别和模板创建等。

## 已知限制

1. **旧版 `.doc` 作为论文原稿一键排版**：当前 Android 端主要支持 `.docx` 原稿；`.doc` 原稿建议先用 Word/WPS 另存为 `.docx`。`.doc` 的自动识别目前用于「从范文/模板生成」模板导入。
2. **`.doc` 模板解析**：使用 Apache POI 3.17（为了兼容 `minSdk 24`）；加密、损坏、Word 6/95 或高度非标准的 `.doc` 可能失败。
3. **PDF 字体**：本地 PDF 渲染使用系统中文衬线/无衬线字体回退，不嵌入商业字体；DOCX 中的字体名会保留，但 PDF 显示与 Word 中安装的字体可能不同。
4. **内容检查**：标题长度、关键词数量、参考文献数量等部分问题按建议提示处理，不会自动编造或改写论文内容。
5. **架构限制**：只打包 `arm64-v8a`，不支持 x86 模拟器或 32 位设备。
6. **文件限制**：上传与解析受 Android 内存和 25 MB 上传上限约束；大文件或复杂图表较多的论文可能需要等待更久。

## 第三方组件

- [Chaquopy](https://chaquo.com/chaquopy/)：在 Android 中运行 Python 与 Java 桥接；
- [Apache POI](https://poi.apache.org/) 3.17：读取旧版 `.doc`；
- [python-docx](https://python-docx.readthedocs.io/)；
- [Flask](https://flask.palletsprojects.com/)；
- [fpdf2](https://py-pdf.github.io/fpdf2/)；
- [Pillow](https://python-pillow.org/)；
- [lxml](https://lxml.de/)；
- [fonttools](https://fonttools.readthedocs.io/)。

## 许可证

本项目采用 **MIT License**，详见 [LICENSE](LICENSE)。

Copyright (c) 2026 Xiaochen (晓尘)。

安装包内也内置 `LICENSE`，主页面和内置规则页底部显示著作权人及 MIT License 链接。

MIT 许可证仅适用于本项目的代码和文档；项目使用的第三方组件（如 Apache POI、Chaquopy、python-docx、Flask、fpdf2 等）仍分别遵循它们自己的许可证，公开发布时请保留相应声明。
