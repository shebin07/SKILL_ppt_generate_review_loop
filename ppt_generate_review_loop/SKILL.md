---
name: ppt-generate-review-loop
description: 文献PDF→PPT生成与自评审闭环工作流。用户上传文献PDF并要求"生成PPT并评审直到通过"时触发；自动执行生成→独立评审→按评审意见修正→最多3轮循环，通过后汇报最终文件。
---

# PPT生成-评审闭环工作流

将一篇文献PDF生成为学术汇报PPT，并通过"自己生成、自己独立评审"的循环直到质量达标。全程不依赖专用子智能体，主agent用内置工具（PDF解析、XML解包、PowerPoint COM）即可完成。

## 命名规范

- 输出目录：`.\文献评述agent\`
- 命名格式：`JC+yyyymmdd_Vn.pptx`
  - `yyyymmdd` = 当天日期
  - `Vn` = 当天解析的第n份PDF（从V1开始，循环修改用V1→V2→V3递增）
  - 例：当天第3份PDF的最终版 → `JC20261212_V3R1.pptx`
- 每轮修改**先复制上一版再改**，不覆盖旧版本

## 循环规则（核心！）

```
第1轮：生成V1 → 评审V1R1
  ↓ 若"不通过"
第2轮：按评审意见修改V1R2 → 评审V1R2
  ↓ 若"不通过"
第3轮：按评审意见修改V1R3 → 评审V1R3
  ↓ 若仍"不通过"
停止，向用户汇报卡点（哪些问题修不掉、为什么）
```

- **最多3轮**。3轮后仍不通过，停下来汇报，不无限循环
- 评审结论只有两种："通过" / "不通过"
- "通过"时若附带可选优化建议，不算不通过，直接交付

## 生成规范（写V1时必须遵循）

### 页面结构
| 页位置 | 内容 |
|---|---|
| P1 封面 | 英文主标题 + 中文副标题 + 期刊卷页 + 通讯作者 + 汇报人 + 日期 |
| P2 通讯作者页 | 联网检索真实信息；代表论文正文只留2篇最相关，其余下沉备注栏 |
| P3 Abstract | **英文原文**（Background/Methods/Results/Conclusions四段，每段加项目符号） |
| P4 Graphical Abstract | 若PDF有GA图，独立一页紧跟Abstract（不要放Results中） |
| P5-6 Introduction | 研究背景与科学问题 |
| P7起 Results | **按结论点分页**：每页=一个Figure/Table截图+结论性标题+3-5条要点解读 |
| 倒数3页 Discussion | ①核心发现与机制 → ②研究优点 → ③局限性与未来方向 |
| 最后1页 | THANK YOU |

### Results标题规范
- ❌ 不要："Figure 2 咖啡时点分层"
- ✅ 要："黎明-上午喝咖啡显著升高全因死亡风险（Figure 2）"

### 排版硬指标
- 页面960×540pt（16:9），安全边距28.35pt
- 所有shape：Left+Width ≤ 931.65 且 Top+Height ≤ 511.65（无溢出）
- 字体**全部统一为"微软雅黑"**（遍历每个run的Font.Name）
- 字号层级：封面主标题32-40pt、页标题24-28pt、正文14-16pt、图注10-12pt
- 图片与文字shape重叠面积 < 10%
- 英文单词不得在中间折行
- 项目符号不得双重（不要手动输入"•"+OOXML自动bullet）

### 数据准确性
- 所有数字（样本量/HR/CI/P值/剂量/分子量）对照PDF原文核验
- 数值标注测定方法（如"30.1 kDa（蛋白质组学测定）"）
- 实验数据标注时间点（如"0 h → 24 h"）

## 评审规范（每轮生成后必须独立执行）

**关键原则：评审时不依赖生成器自报，必须独立解包核对。**

### 评审清单
1. **内容准确性**：封面标题、Abstract英文原文、Results结论性标题、Discussion三页结构、关键数据抽查3-5个与PDF原文比对
2. **排版检查**（PowerPoint COM遍历shape）：
   ```powershell
   $ppt = New-Object -ComObject PowerPoint.Application
   $pres = $ppt.Presentations.Open("路径", $true, $false, $false)
   # 遍历每页每个shape，输出 Left/Top/Width/Height/Font.Name/Text前30字
   # 检查溢出、字体统一性、图片遮挡
   ```
3. **旧论文残留**：解包grep上一批论文关键词（如PCOS/香蕉/咖啡/NHANES/desF等），命中=0
4. **结构完整性**：页数、无空白页、无冗余页

### 评审输出格式
```
评审结论：通过 / 不通过
- 通过：列出亮点（数据精度/标题结论化/结构）
- 不通过：问题清单按严重程度排序（页码/shape/问题/修正建议）
```

## 修正规范（不通过时）

- 逐条对照评审意见修改，**只改有问题的shape**，不重写整个PPT
- 用PowerPoint COM：`$shape.TextFrame.TextRange.Text = $newText` 或修改 `Shape.Width/Height/Left/Top`
- 修改后重新走评审清单验证

## 最终交付汇报格式

通过后向用户汇报：
1. 最终文件链接（computer://）
2. 循环轮次（1轮/2轮/3轮通过）
3. 每轮修正清单（V1→V2→V3各改了什么）
4. 最终页数与结构简表
5. 可选优化建议（如有）

## 常见坑（血泪教训）

1. **生成器声称改了但实际没改**：评审必须独立解包grep关键词，不能信自报
2. **段落级字体≠shape级字体**：统一字体要遍历每个run，不能只设shape级
3. **文本框溢出**：TextFrame有自动缩放，修改Width后要重新回读Right值
4. **中文路径COM异常**：若COM打不开，可用python-pptx兜底，但最后必须用COM重新验证
5. **Graphical Abstract位置**：放Abstract后面（P4），不要混进Results
