# 解析难例 10 则（来自真实开题报告，fields → 期望输出）

解析时对照这些例子处理边界情况。完整 41 条见 `tests/render-cases.json` golden 用例。

## 1. 中文 4 作者未缩"等"（原 [11]）
原文：`吴康清, 黄利平, 李伯舒, 石金大. 基于故障知识库的机械零部件故障管理支持系统[J]. 图学学报, 2019, 40(3): 623-630. DOI: 10.11996/JG.j.2095-302X.2019030623.`
→ 存全部 4 位 zh 作者（render 自动截断）；doi 字段存值（默认剥离）。
期望：`吴康清,黄利平,李伯舒,等. 基于故障知识库的机械零部件故障管理支持系统[J]. 图学学报, 2019, 40(3): 623-630.`

## 2. 英文 5 作者未缩 et al.（原 [22]）
原文：`Liu Y, Zhou Y, Liu Y, Xu Z, He Y. Intelligent Fault Diagnosis for CNC …[J]. Engineering, 2025, 53: 311-322. DOI: …`
→ 5 位 en 作者全存；有卷无期。
期望：`LIU Y, ZHOU Y, LIU Y, et al. Intelligent Fault Diagnosis for CNC Through the Integration of Large Language Models and Domain Knowledge Graphs[J]. Engineering, 2025, 53: 311-322.`

## 3. 原文已截断（原 [15]）
原文：`Ma X, Gong Y, He P, et al. Query rewriting …[C]//Proceedings of EMNLP 2023. 2023: 5303-5315.`
→ 只存前 3 人 + `authors_truncated: true`（不能丢 et al.）。
期望：`MA X, GONG Y, HE P, et al. Query rewriting in retrieval-augmented large language models[C]//Proceedings of EMNLP 2023. 2023: 5303-5315.`

## 4. arXiv 预印本类型存疑（原 [16]）
原文：`Chen J, Xiao S, Zhang P, et al. BGE M3-embedding: …[J/OL]. arXiv:2402.03216, 2024.`
→ journal="arXiv:2402.03216"，online=true，`needs_review: ["arXiv 预印本类型标识存疑：[J/OL] 或 [EB/OL]，请人工确认"]`，confidence 0.75。不擅自改类型。

## 5. 缺页码（原 [21]）
原文：`王鑫林, 李岩, 马超凡, 等. 检索增强生成综述: 方法与应用[J]. 计算机科学, 2026, 53(7).`
→ pages=null，needs_review 提示补充。期望输出保留 `53(7).` 结尾，warning 记录，不编造页码。

## 6. 期号零填充（原 [26]）
原文：`…电力系统自动化, 2022, 46(03): 1-13.`
→ issue 存 "03"，render 去零为 (3)，warning 记录。

## 7. 无卷有期 + 年后缺逗号（原 [39]）
原文：`陶黎娟. 设计科学与企业信息系统研究框架初探[J]. 科技管理研究, 2009(1): 244-247.`
→ volume=null, issue="1"。期望：`…科技管理研究, 2009, (1): 244-247.`

## 8. 团体标准编制说明 [R/OL] 无作者（原 [34]）
原文：`《火力发电厂智能运维 设备智能管理系统》团体标准编制说明[R/OL]. [2026-11-20]. https://www.ttbz.org.cn/upload/file/20230926/6383133687168374019728429.pdf.`
→ authors=[]，type=R，online=true，access_date="2026-11-20"，url 存值。
注意：`[2026-11-20]` 是访问日期，**不是正文引用**（extract 已排除）。

## 9. 国家标准 [S]（原 [37]）
原文：`国家市场监督管理总局, 国家标准化管理委员会. 标准化工作导则 第1部分: 标准化文件的结构和起草规则: GB/T 1.1—2020[S]. 北京: 中国标准出版社, 2020.`
→ 机构作者按 zh；title 不含标准号；standard_no="GB/T 1.1—2020"。

## 10. 译著 + 音译作者（原 [38]）
原文：`劳顿 K C, 劳顿 J P. 管理信息系统[M]. 原书第15版. 黄丽华, 俞东慧, 译. 北京: 机械工业出版社, 2018.`
→ zh 作者 name 原样 "劳顿 K C"；edition="原书第15版"；translators="黄丽华, 俞东慧, 译"。
期望：`劳顿 K C,劳顿 J P. 管理信息系统[M]. 原书第15版. 黄丽华, 俞东慧, 译. 北京: 机械工业出版社, 2018.`

## 附：专著引文页码（原 [41]）
`赫伯特·西蒙. 关于人为事物的科学[M]. 北京: 解放军出版社, 1985: 4.`
→ M 类型 pages="4"（引用页码），渲染为 `1985: 4.`，不是缺页码 warning。