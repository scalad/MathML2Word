# MathMLConvert：基于 MathType SDK 的公式转换工具

将试题中的 MathML 公式转换为 MathType Equation 对象并写入 Word，是“试题在线转 Word”方案中实际采用的转换路线。整体方案见 [试题在线转word方案](../doc/方案/试题在线转word方案.pptx)。

## 目录说明

| 目录 | 内容 |
|---|---|
| `程序/` | `ConvertEquations.exe` 转换程序，依赖 `MT6.dll`、`MTSDKDN.dll`（MathType SDK 的 .NET 封装） |
| `文档/` | `试题Demo.xls` 输入样例（含 HTML + MathML 的试题数据），`试题Demo.doc` 输出样例 |
| `MathType/` | `MathTypeSDK6.9.zip`，MathType 官方 SDK 6.9 |

## 环境要求

- Windows，已安装 MathType 6.9（需正版授权，安装包请从官方渠道获取）
- MathType SDK 6.9（本目录 `MathType/MathTypeSDK6.9.zip`）

## 运行

1. 双击 `程序/ConvertEquations.exe`，按一次回车；
2. 选择 `文档/试题Demo.xls`，程序开始转换；
3. 若遇到无法处理的公式，程序会自动退出，可对照 [无法处理公式](../doc/无法处理公式/) 与 [所有公式转换问题](../doc/方案/所有公式转换问题.doc) 排查。

转换程序的源码实现见 [MathML2MathTypeEquation](https://github.com/scalad/MathML2MathTypeEquation)。