# 脱敏复用模板只读核验

`audit_template.py` 是面向脱敏复用模板的只读核验 CLI。它只使用 Python 3.10+ 标准库，直接读取 DOCX/ZIP 部件，不把任何 ZIP 成员解压到磁盘，也不修改输入文件。它不是自动脱敏器，不会删文字、批注、修订或图片，也不宣称“完全脱敏”。

## 用法

```bash
PYTHONDONTWRITEBYTECODE=1 python3 .agents/skills/hetong-word/scripts/audit_template.py \
  模板一.docx 模板二.docx \
  --zip 上游采购_模板.zip \
  --sensitive-words 敏感词.txt \
  --out 核验结果.json
```

`docx` 可传一个或多个文件。`--zip` 为可选复用包；包内每个 `.docx` 会被同样核验，并按不含目录的文件名与本地 DOCX 做成员/hash 比对。包的成员清单包含安全路径、中文名称、字节数和 SHA-256；重复成员、路径穿越/控制字符、非 DOCX 文件以及常见内部记录（如 `.md`、`.json`、`~$*`、`.DS_Store`、`__MACOSX`）会报告。ZIP 只在内存中读取。

`--sensitive-words` 是 UTF-8 文本文件，每行一个字面词；空行和 `#` 开头的行忽略。检查覆盖正文（包括跨 run 的段落文字及 XML 属性）、页眉、页脚、脚注/尾注、批注 XML、文档属性和 ZIP 成员名。输出只包含定位和分类；清单中的成员名会遮蔽命中词，不回显敏感词或命中文本。

## 结果与退出码

标准输出和 `--out`（如指定）都是 JSON。`findings` 中每项只有 `location` 与 `category`；`machine_errors` 同样只给定位和类别。

* `0`：输入可解析，未发现机器核验项或人工复核项（`status=pass`）。
* `1`：发现残留审阅记录、身份元数据、外链/嵌入、敏感词、ZIP 清单差异或图片等需人工处理的项目（`status=manual_review`）。图片只标为 `image_manual_review`，不等于必须删除。
* `2`：输入不可读、不是 DOCX/ZIP、加密/超限、XML 不可解析或输出不可写（`status=machine_error`）。审计结果不应被当作通过。

主要分类包括：`residual_comment`、`residual_comment_reply`、`residual_comment_anchor`、`comment_relationship_missing`、`comment_relationship_hanging`、`comment_content_type_missing`、`comment_content_type_dangling`、`comment_relationship_dangling`、`residual_revision`、`review_tracking`、`hidden_text`、`metadata_identity`、`metadata_people_identity`、`external_link`、`embedded_object`、`image_manual_review`、`sensitive_word`、`zip_duplicate_member`、`zip_duplicate_basename`、`zip_duplicate_content`、`zip_unsafe_path`、`zip_internal_record`、`zip_manifest_ambiguous`、`zip_manifest_hash_mismatch`。

清单比对不会用一份文件冒充两份：同一 ZIP 内不同目录的同名 DOCX、大小写冲突的成员、本地输入的同名 DOCX 和重复内容都会单独报告并阻止该项被视为唯一匹配。ZIP 成员拒绝绝对路径、Windows 盘符/冒号、反斜杠、控制字符和路径穿越。`--out` 只允许独占新建文件；已有文件、规范路径别名、符号链接和硬链接均拒绝覆盖。

## 覆盖边界

工具核对 OOXML 结构、审阅留痕、明显元数据身份、关系中的外链、嵌入部件、文本敏感词、ZIP 安全与内容哈希；不能判断法律/语义是否合适，不能完成视觉排版或图片内容识别，不能保证隐藏数据、字段结果、宏行为或原生 Word/WPS 往返后的全部状态。交付前仍需人工确认图片、版面、隐藏内容和业务上允许保留的对象。
