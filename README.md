# MathML2Word：将 MathML 公式转换为 Word 文档

[MathML](https://zh.wikipedia.org/wiki/%E6%95%B0%E5%AD%A6%E7%BD%AE%E6%A0%87%E8%AF%AD%E8%A8%80)（Mathematical Markup Language）是基于 XML 的数学公式标记语言，自 2015 年起成为 HTML5 的一部分和 ISO 标准。Word 中的公式则使用微软的 OMML（Office Math Markup Language）以 XML 结构存储，MathML 无法直接写入 Word，必须先做转换。

本仓库源自“试题在线转 Word”项目：题库平台的试题以 HTML + MathML 存储，需要导出为线下 Word 试卷，其中公式转换是核心难点。仓库包含两条技术路线的实现，以及当年的方案文档、测试统计与异常案例。

## 技术路线

### 路线一：MathML → OMML → docx（Open XML SDK）

利用 Office 自带的转换文件 `MML2OMML.xsl` 将 MathML 转为 OMML，再用 [Open XML SDK](https://github.com/OfficeDev/Open-XML-SDK) 写入 docx。将 MathML 公式以文本形式粘贴到 Word 时会自动变成 Word 公式，背后正是这个 XSL 在起作用。

- `MML2OMML.xsl` 位于 Office 安装目录，如 `%ProgramFiles%\Microsoft Office\Office16\`（同目录下的 `OMML2MML.xsl` 用于反向转换，这里用不到）
- 需要安装根目录的 [Open XML SDK 2.5 安装包](OpenXMLSDKToolV25.msi)，提供 `DocumentFormat.OpenXml.dll`
- 示例输入 [test1.xml](test1.xml)、[test2.xml](test2.xml)，输出为 [template.docx](template.docx)

![公式示例](doc/image/20170725164448.png)

上图公式对应的 MathML：

```xml
<math xmlns="http://www.w3.org/1998/Math/MathML" mathvariant='italic' display='inline'>
    <msub>
        <mi>R</mi>
        <mi>i</mi>
    </msub>
    <msup>
        <mtext></mtext>
        <mi>j</mi>
    </msup>
    <msub>
        <mtext></mtext>
        <mtext>kl</mtext>
    </msub>
    <mo>=</mo>
    <msup>
        <mi>g</mi>
        <mtext>jm</mtext>
    </msup>
    <msub>
        <mi>R</mi>
        <mtext>imkl</mtext>
    </msub>
    <mo>+</mo>
    <msqrt>
        <mn>1</mn>
        <mo>-</mo>
        <msup>
            <mi>g</mi>
            <mtext>jm</mtext>
        </msup>
        <msub>
            <mi>R</mi>
            <mtext>mikl</mtext>
        </msub>
    </msqrt>
</math>
```

核心代码见 [OpenXML-SDK/Program.cs](OpenXML-SDK/Program.cs)（.NET Framework 4.0 控制台程序，实现参考了 [Stack Overflow 上的讨论](https://stackoverflow.com/questions/10993621/openxml-sdk-and-mathml)）：

```C#
public static void MathML2Word()
{
    XslCompiledTransform xslTransform = new XslCompiledTransform();
    xslTransform.Load(@"C:\Program Files (x86)\Microsoft Office\Office14\MML2OMML.xsl");

    // Load the file containing your MathML presentation markup.
    using (XmlReader reader = XmlReader.Create(File.Open("../../../test1.xml", FileMode.Open)))
    {
        using (MemoryStream ms = new MemoryStream())
        {
            XmlWriterSettings settings = xslTransform.OutputSettings.Clone();

            // Configure xml writer to omit xml declaration.
            settings.ConformanceLevel = ConformanceLevel.Fragment;
            settings.OmitXmlDeclaration = true;
            XmlWriter xw = XmlWriter.Create(ms, settings);
            // Transform our MathML to OfficeMathML
            xslTransform.Transform(reader, xw);
            ms.Seek(0, SeekOrigin.Begin);
            StreamReader sr = new StreamReader(ms, Encoding.UTF8);

            string officeML = sr.ReadToEnd();

            // Create a OfficeMath instance from the OfficeMathML xml.
            DocumentFormat.OpenXml.Math.OfficeMath om = new DocumentFormat.OpenXml.Math.OfficeMath(officeML);

            using (WordprocessingDocument package = WordprocessingDocument.Create("../../../template.docx", WordprocessingDocumentType.Document))
            {
                package.AddMainDocumentPart();
                package.MainDocumentPart.Document =
                  new DocumentFormat.OpenXml.Wordprocessing.Document(
                    new Body(
                      new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new Run(
                          new Text("  ")))));
                package.MainDocumentPart.Document.Save();
            }

            using (WordprocessingDocument wordDoc = WordprocessingDocument.Open("../../../template.docx", true))
            {
                DocumentFormat.OpenXml.Wordprocessing.Paragraph par =
                  wordDoc.MainDocumentPart.Document.Body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().FirstOrDefault();

                foreach (var currentRun in om.Descendants<DocumentFormat.OpenXml.Math.Run>())
                {
                    // Add font information to every run.
                    DocumentFormat.OpenXml.Wordprocessing.RunProperties runProperties2 =
                      new DocumentFormat.OpenXml.Wordprocessing.RunProperties();
                    currentRun.InsertAt(runProperties2, 0);
                }
                par.Append(om);
            }
        }
    }
}
```

### 路线二：MathML → MathType Equation → Word（MathType SDK）

调用 MathType 官方 SDK，把试题中的 MathML 转换为 MathType Equation 对象粘贴到 Word。MathType 原生支持的公式类型此路线均可覆盖，是“试题在线转 Word”方案实际采用的路线。完整流程：从题库导出的数据先做 XML 预处理（按原文本顺序分离 HTML 标签与 `<math>` 标签），再通过 Interop.Word 设置 Word 排版格式，最后逐个转换公式。

工具、Demo 与运行方法见 [MathMLConvert 说明](MathMLConvert/README.md)。

## 系统架构与流程

![MathML 转 Word 系统架构](doc/image/mathml转word系统架构.png)

![MathML 转 Word 流程图](doc/image/mathml转word流程图.png)

## 目录结构

```
├── OpenXML-SDK/               路线一：Open XML SDK 控制台示例（Program.cs）
├── MathMLConvert/             路线二：MathType SDK 转换工具 + Demo + SDK 压缩包
├── examples/6套试卷Word/      试卷样例：xls 输入与对应的 doc 输出
├── doc/
│   ├── 方案/                  方案 PPT、设计方案文档、公式转换问题汇总
│   ├── 测试统计/              各学科异常统计与错误标签统计表格
│   ├── 无法处理公式/          无法转换的公式截图（按学科分类）及题目清单
│   ├── 案例/                  特殊题型案例截图（连线题、加点、波浪线等）及对应题目 ID
│   └── image/                 文档配图
├── test1.xml / test2.xml      路线一的 MathML 测试输入
├── template.docx              路线一的输出文档
└── OpenXMLSDKToolV25.msi      Open XML SDK 2.5 安装包
```

## 方案文档

- [试题在线转word方案](doc/方案/试题在线转word方案.pptx)：项目背景、可行性分析、方案设计、实施计划与风险
- [题目在线解析到word设计方案](doc/方案/题目在线解析到word设计方案.docx)：概要设计与详细设计（XML 预处理、Word 格式预处理、试题转 Word 流程）
- [所有公式转换问题](doc/方案/所有公式转换问题.doc)：公式转换问题逐条记录

背景：题库平台线下制作（Word 版）周期长、管理成本高，线上制作（网页版）效率高但只进不出，因此需要在线题目导出至 Word 的能力。试题数据包含 HTML 标签与 MathML 两种格式，后者是转换的重点与难点。

## 测试情况

对近期搜索量最高的试题样本进行批量转换测试，结果如下（明细见 [测试统计](doc/测试统计/)）：

| 学科 | 总题量 | 异常题量 | 其中乱码 | 其中缺图 |
|---|---|---|---|---|
| 数学 | 1000 | 281 | 257 | 24 |
| 化学 | 500 | 179 | 177 | 2 |
| 物理 | 500 | 114 | 85 | 29 |

平台整体分析（见方案 PPT）：公式转换异常题目占比约 1.4%，其中约 6% 暂无法通过方案解决。数学公式种类多、化学方程式复杂，异常率相对偏高，但整体转换成功率较高。

## 已知问题与案例

主要异常类型及解决思路（详见方案 PPT“公式转换异常详细解决方案”）：

1. `<mo>∆</mo>`：MathType 不识别该符号，改为可识别的 Unicode 编码 `<mo>&#x0394;</mo>`；
2. MathJax 与 MathType 对 MathML 的解析差异：对源数据做结构位置转换；
3. `<menclose notation="verticalstrike">` 等标记：MathType 不支持，需特殊处理；
4. `<mo>⨸</mo>`：找不到 Unicode 编码及可替换符号，使用图片替换；
5. 无法识别、无法转换且图片无法替换的公式：见 [无法处理公式](doc/无法处理公式/无法转换公式题目.xlsx)。

特殊题型（选择填空、连线、连词成句、加点、下划线、波浪线等）的排版案例见 [doc/案例/](doc/案例/案例试题对应ID.txt)。

## 参考资料

- [MathML 维基百科](https://zh.wikipedia.org/wiki/%E6%95%B0%E5%AD%A6%E7%BD%AE%E6%A0%87%E8%AF%AD%E8%A8%80)
- [Office Open XML 维基百科](https://zh.wikipedia.org/wiki/Office_Open_XML)
- [Open XML SDK](https://github.com/OfficeDev/Open-XML-SDK)
- [MathML2MathTypeEquation](https://github.com/scalad/MathML2MathTypeEquation)：路线二转换程序的源码实现