# ZoteroLinkCitation

> 一个 MS Word VBA 宏，把 Zotero 引文自动超链接到对应的参考文献条目。
> Ctrl + 点击正文引文 → 直接跳到文末那条参考文献。



![Platform](https://img.shields.io/badge/platform-Word%20\(Windows%20%7C%20macOS\)-blue)



![Language](https://img.shields.io/badge/language-VBA-orange)



![CSL](https://img.shields.io/badge/CSL-GB%2FT%207714--2025-red)



* 原作者：altair\_wei@outlook.com

* 原项目：[https://github.com/altairwei/ZoteroLinkCitation](https://github.com/altairwei/ZoteroLinkCitation)

* 本版本：新增 **GB/T 7714-2025** 支持，并做了 **macOS 兼容性** 改进



***

## 目录



* [工作原理](#工作原理)

* [特性](#特性)

* [支持的引文样式](#支持的引文样式)

* [安装方法](#安装方法)

* [使用方法](#使用方法)

* [自定义超链接样式](#自定义超链接样式)

* [注意事项](#注意事项)

* [内部实现要点](#内部实现要点)

* [调试模式](#调试模式)

* [常见问题](#常见问题)

* [与原文的差异（本版本改动摘要）](#与原文的差异本版本改动摘要)

* [License](#license)



***

## 工作原理

在 Word 中，Zotero 插件生成的引文和参考文献是**相互独立的两个域（field）**：



| 域代码                 | 内容                 |
| ------------------- | ------------------ |
| `ADDIN ZOTERO_ITEM` | 正文 / 脚注 / 尾注中的每条引文 |
| `ADDIN ZOTERO_BIBL` | 文末的参考文献列表          |

宏的处理流程：



1. **解析引文**：读取每个 `ADDIN ZOTERO_ITEM` 域里内嵌的 CSL JSON 数据，提取每条引文的标题；

2. **建书签**：在 `ADDIN ZOTERO_BIBL` 参考文献域中查找对应标题所在位置，就地创建书签；

3. **建超链接**：在正文的引文文本上创建指向该书签的内部超链接。

处理完成后，按住 **Ctrl** 点击正文中的引文，即可跳转到文末对应的参考文献条目。

## 特性



* ✅ 覆盖 **正文、脚注、尾注** 三个 story 中的全部引文域

* ✅ 支持作者 - 年份、作者 - 日期、数字方括号、数字圆括号、数字无括号五类引文格式

* ✅ 支持 **GB/T 7714-2025 作者 - 日期**（全角标点、同年多篇合并、日期范围、"无日期"）

* ✅ **纯 VBA** 实现 JSON tokenizer 与 XML 解析，macOS 上无需 `VBScript.RegExp` / `MSXML2.DOMDocument`

* ✅ 用完整 Unicode 标题的 **64 位哈希**生成书签名，解决中文（CJK）标题截断后同名冲突

* ✅ 运行前检测已有内部超链接，避免重复运行破坏链接目标

* ✅ 可选自定义超链接样式；提供无交互的批处理版本与逐步调试模式

## 支持的引文样式



| 类别                      | 样式 ID                                                                                                                                                                                                                                                                                          |
| ----------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 作者 - 年份                 | `apa`、`chicago-author-date`、`harvard-cite-them-right`、`american-political-science-association`、`american-sociological-association`、`the-geological-society-of-america`、`modern-language-association`、`molecular-plant`、`elsevier-harvard`、`china-national-standard-gb-t-7714-2015-author-date` |
| 作者 - 日期（GB/T 7714-2025） | `china-national-standard-gb-t-7714-2025-author-date`                                                                                                                                                                                                                                           |
| 数字（方括号）                 | `ieee`、`china-national-standard-gb-t-7714-2015-numeric`、`china-national-standard-gb-t-7714-2025-numeric`、`bmc-medicine`、`multidisciplinary-digital-publishing-institute`、`acm-sig-proceedings`、`acm-sig-proceedings-long-author-list`                                                          |
| 数字（圆括号）                 | `vancouver`                                                                                                                                                                                                                                                                                    |
| 数字（无括号）                 | `american-chemical-society`、`american-medical-association`、`nature`                                                                                                                                                                                                                            |

> 若当前文档使用的样式不在上表中，宏会报错并退出。

## 安装方法

### Windows



1. 打开 Word，按 `Alt + F11` 打开 VBA 编辑器；

2. 菜单 **File → Import File...**，选择 `ZoteroLinkCitation.bas`；

3. 保存文档（存为 `.docm` 格式），或把模块放入 **Normal 模板**，以便对所有文档生效。

### macOS



1. 打开 Word，按 `Option + F11` 打开 VBA 编辑器；

2. 同样通过 **File → Import File...** 导入 `ZoteroLinkCitation.bas`；

3. 本版本已内置纯 VBA 的 JSON tokenizer 与 XML 解析，不依赖 `VBScript.RegExp` / `MSXML2.DOMDocument`，可直接在 Mac 上运行。

## 使用方法

### 快捷运行



1. 在 Word 中打开**已用 Zotero 插入引文和参考文献**的文档；

2. 按 `Alt + F8`，选择下列宏之一运行。



| 宏名                                  | 说明                                   |
| ----------------------------------- | ------------------------------------ |
| `ZoteroLinkCitationAll`             | 处理全文档（含脚注、尾注）。会询问是否进入调试模式、是否自定义超链接样式 |
| `ZoteroLinkCitationAllNoPrompt`     | 处理全文档，无任何交互提示（适合批处理 / 自动化）           |
| `ZoteroLinkCitationWithinSelection` | 仅处理当前选中的域                            |

运行结束后弹出提示：`Linked N Zotero citations.`（N 为本次处理的引文数量）。

> 💡 建议在
>
> **未链接的副本**
>
> 上运行，并保留一份处理前的备份。

## 自定义超链接样式

运行 `ZoteroLinkCitationAll` 时，宏会询问是否输入一个 Word 样式名（如 `Hyperlink` 或自定义样式）：



* **输入样式名** → 所有生成的超链接应用该样式；

* **留空** → 使用默认超链接样式，但把字体颜色改为黑色（保留下划线）。

## 注意事项

### 1. 仅支持 "Fields" 类型引文

Zotero 文档首选项必须为 **Fields** 模式，而非 Bookmarks 模式。

若为 Bookmarks 模式，宏会提示：



```
Only support 'Fields' type citations
```

**解决方法**：Word → `Zotero` 选项卡 → **Document Preferences** → **Advanced Options** → 确认未勾选 *Store citation as bookmarks*，取消勾选后刷新引文。

### 2. 不要对已链接的文档重复运行

宏运行前会检查文档中是否已存在内部超链接（排除目录 `_Toc` / `_RefToc`）。一旦检测到已有超链接，就会拒绝执行，以免破坏已有的链接目标。

**建议**：始终在未链接的副本上运行。若上次运行留下了损坏的链接，请先从备份恢复。

### 3. 参考文献标题匹配

宏通过 `itemData.title` 在参考文献域中定位条目，因此：



* 引文标题与参考文献标题必须一致（**忽略大小写**）；

* 若某条引文在参考文献中找不到对应标题，会弹窗提示（notify 模式下），可选择跳过或中止。

### 4. 书签命名



* Word 书签名称最长 40 字符，不能以数字开头，且不能含非法字符；

* 本版本用完整 Unicode 标题的 **64 位哈希**生成书签后缀（`BookmarkHash`），避免不同 CJK 标题因长度相同而产生冲突；

* 命名格式：`可读前缀（最多 23 字符）_16位十六进制哈希`。

### 5. 脚注与尾注

宏会遍历**正文、脚注、尾注**三个 story 中的所有域，引文出现在脚注 / 尾注中同样会被链接。

### 6. GB/T 7714-2025 特殊处理

GB/T 7714-2025 作者 - 日期样式使用**全角标点**（`（`、`）`、`，`、`；`），且同一作者的多个年份会合并展示，例如：



```
（张三，2020a，2021；李四，无日期）
```

宏通过 `ExtractAuthorDate2025Citations` 对每个年份 / 日期 token **单独建链**，确保每条引文都正确指向其参考文献条目；同时兼容 ASCII 标点的旧版输出。

## 内部实现要点



| 模块 / 函数                                  | 作用                                                                                |
| ---------------------------------------- | --------------------------------------------------------------------------------- |
| `ParseJSON` / `Tokenize` / `TokenizeVBA` | 纯 VBA JSON 解析器（Mac 上用 `TokenizeVBA` 替代正则）                                         |
| `GetZoteroPrefs`                         | 从文档 `CustomDocumentProperties` 的 `ZOTERO_PREF*` 中提取 Zotero 配置（支持 XML 与 JSON 两种格式） |
| `ExtractCitations`                       | 根据样式 ID 分派到对应的引文提取函数                                                              |
| `ExtractAuthorYearCitations`             | 作者 - 年份样式（APA 等）                                                                  |
| `ExtractAuthorDate2025Citations`         | GB/T 7714-2025 作者 - 日期样式                                                          |
| `ExtractNumberInBrackets`                | `[1]`、`[2]` 形式（IEEE）                                                              |
| `ExtractSerialNumberCitations`           | 序列号形式，支持 `1-3,5` 范围（Vancouver、GB/T 7714 数字等）                                      |
| `ConvertToBookmarkName` / `BookmarkHash` | 生成不冲突的书签名称                                                                        |
| `GetAllFields`                           | 收集正文、脚注、尾注中的所有域                                                                   |
| `RemoveHtmlTags`                         | 去除标题中的 `<i>`、`<sub>`、`<sup>` 等标签                                                  |

## 调试模式

运行 `ZoteroLinkCitationAll` 时选择 **"Yes"** 进入调试模式，宏会：



1. 每处理完一个引文域就滚动到该位置并高亮；

2. 弹出对话框显示当前引文域文本，询问是否继续。

便于逐步排查匹配失败的问题。

## 常见问题

**Q：运行时提示&#x20;**`Can not find Zotero Preference in this document.`

A：文档未用 Zotero 插入过引文，或 Zotero 首选项已被清除。重新插入 / 刷新一次 Zotero 引文即可。

**Q：提示&#x20;**`Can not find Zotero bibliography field.`

A：文档中没有参考文献域（`ADDIN ZOTERO_BIBL`）。请先在 Zotero 中点击 **Add/Edit Bibliography**。

**Q：提示&#x20;**`The current citation style is not yet supported: xxx`

A：当前样式不在支持列表。可在 `isSupportedStyle` 函数的 `predefinedList` 中添加样式 ID，并在 `ExtractCitations` 中为其指定提取方式。

**Q：macOS 上运行报错？**

A：本版本已移除 macOS 不支持的 `VBScript.RegExp`、`MSXML2.DOMDocument` 依赖，所有 JSON / XML 解析均由纯 VBA 实现。

**Q：标题匹配失败但参考文献中确实存在？**

A：检查标题中是否含特殊字符（如 `&`、全角字符）。匹配使用 `Find.Text = Left(title, 255)`，且 `MatchCase = False`、`MatchWildcards = False`。

## 与原文的差异（本版本改动摘要）



* 新增 `china-national-standard-gb-t-7714-2025-author-date` 与 `china-national-standard-gb-t-7714-2025-numeric` 支持；

* 新增 `ExtractAuthorDate2025Citations`，支持全角标点、合并年份、日期范围、"无日期" 文本；

* 新增纯 VBA 的 `TokenizeVBA` JSON tokenizer，Mac 上不再依赖 `VBScript.RegExp`；

* 新增纯 VBA 的 XML 属性 / `<pref>` 解析函数，Mac 上不再依赖 `MSXML2.DOMDocument`；

* 书签哈希从 3 位数字改为 64 位哈希，解决 CJK 标题冲突；

* 运行前检测已存在的内部超链接，防止误操作破坏已有链接；

* `GetAllFields` 支持脚注与尾注；

* 书签范围收缩，避免首 / 末条目书签扩展到整个参考文献域。

## License

沿用原项目的许可协议。



***

原作者：altair\_wei@outlook.com ｜ 原项目：[https://github.com/altairwei/ZoteroLinkCitation](https://github.com/altairwei/ZoteroLinkCitation)