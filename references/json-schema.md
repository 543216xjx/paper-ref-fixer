# JSON Schema（四个中间文件）

## document.json（extract 输出，对 LLM 只读）

```jsonc
{
  "source": "输入.docx",
  "paragraphs": [{
    "p_index": 80,              // 全局 w:p 文档序（含表格内段落），唯一锚点
    "style": "12",              // pStyle val，可空
    "text": "…系统分析方法[1][2]，…",  // 直接子 run 的 w:t 拼接
    "runs": [{ "r_index": 0, "text": "…", "rpr_xml": "<w:rPr>…</w:rPr>"|null,
               "superscript": false, "field_result": false }],
    "spans": [[0, 29, 0]],      // [字符起, 字符止, run_index]
    "num_pr": {"num_id": 1, "ilvl": 0} | null,
    "bookmarks": ["_GoBack"],
    "fields": [{"instr": "REF _Ref31134 \\r \\h", "cached": "[1]"}]
  }],
  "list_region": {
    "heading_p_index": 103,
    "entries": [{ "p_index": 104, "label_number": 1,
                  "raw_text": "[1] 易树平, …", "body": "易树平, …",
                  "numbered": true }]        // numbered 仅自动编号列表
  } | null,
  "citation_candidates": [{ "p_index": 80, "run_index": 0,
                            "char_start": 29, "char_end": 32,
                            "raw": "[1]", "number": 1 }],
  "numbering": { "existing_nums": {"1": 0}, "abstracts": {"0": {"lvl_text": "%1、", "has_pstyle": false}},
                 "max_abstract_id": 0, "max_num_id": 1 },
  "max_bookmark_id": 0
}
```

## entries.json（LLM 产出 → render 回填）

```jsonc
{
  "options": { "strip_doi": true },
  "entries": [{
    "id": "e1",
    "label_number": 1,             // 原手打编号（自动编号列表用位置序）
    "source_p_index": 104,         // 必须等于 document.json 对应条目 p_index
    "original_text": "[1] 易树平, 郭伏. …",
    "fields": {
      "authors": [{"lang":"zh","name":"易树平"} | {"lang":"en","family":"Polanyi","given":"M"}],
      "authors_truncated": false,  // 原文已"等/et al."截断时为 true
      "title": "基础工业工程",
      "type": "M",                 // J|M|C|D|S|R|EB
      "online": false,             // /OL
      "journal": null, "year": 2022, "volume": null, "issue": null, "pages": null,
      "edition": "3版", "place": "北京", "publisher": "机械工业出版社",
      "container": null,           // [C]// 会议录名
      "translators": null,         // "黄丽华, 俞东慧, 译"
      "standard_no": null,         // [S] 标准号
      "url": null, "access_date": null, "doi": null
    },
    "confidence": 0.99,
    "needs_review": [],            // 存疑问题列表（向用户提问用）
    "keep_original": false,        // true = 降级保留原文
    "rendered": null,              // render 回填，禁止手改
    "warnings": []                 // render 回填
  }]
}
```

## plan.json（auto-plan 生成；LLM 仅可修订 citation_ops[].entry_id）

```jsonc
{
  "options": { "reorder_by_first_cite": true, "strip_doi": true, "update_fields": true },
  "list_order": ["e1", "e2"],      // 最终列表顺序
  "bookmarks": { "e1": "_Ref90001" },
  "entry_ops": [{ "p_index": 104, "entry_id": "e1", "new_text": "易树平,郭伏. …" }],
  "citation_ops": [{ "p_index": 80, "run_index": 0, "char_start": 29, "char_end": 32,
                     "entry_id": "e1", "cached_number": 1 }],
  "numbering": { "num_id": 2, "abstract_num_id": 1 },
  "reorder_map": { "1": 1 },
  "dangling_citations": [],        // 正文 [n] 无对应条目
  "uncited_entries": [],
  "max_bookmark_id": 0
}
```

## report.json（verify 输出）

```jsonc
{
  "output": "输出.docx",
  "checks": [{ "name": "field_cache_matches_position", "ok": true, "detail": "" }],
  "failed": 0,
  "reorder_map": {}, "dangling_citations": [], "uncited_entries": [],
  "numbered_entries": 41, "citation_fields": 48
}
```

校验项：root_tag_compatible / zip_parts_preserved / other_parts_byte_identical /
count_tbl / count_tr / count_tc / numbered_count / field_cache_matches_position /
field_count / all_bookmarks_present / untouched_paragraphs_lossless。