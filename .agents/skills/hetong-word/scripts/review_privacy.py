"""Find obvious private-document referrals in Word review text.

This deliberately reports categories, not the matched sensitive text. It is a
guard for obvious disclosures, not a replacement for semantic review.
"""
import re
import unicodedata


RULES = (
    ('internal_document', re.compile(
        r'(?:内部|本版|本次|另附|配套)(?:[^。；;!?！？]{0,24})'
        r'(?:报告|底稿|核验记录|修订说明|问题清单)|'
        r'(?:审核|审查|复核|风险分析)报告|内部(?:底稿|台账|核验记录)')),
    ('document_referral', re.compile(
        r'(?:详见|参见|参阅|另见|查阅|参考|参照|按照|根据|按|见)'
        r'[^。；;!?！？]{0,80}(?:报告|另一份文件|另一份文档|其他文件|其他文档|修订说明|核验记录|(?:审核|审阅|审查|评审)意见|另附说明)|'
        r'(?:详见|参见|参阅|另见|查阅)[《“\"]|'
        r'(?:see|referto|accordingto)(?:the)?[^。；;!?！？]{0,60}(?:report|reviewmemo|reviewnotes|anotherfile)')),
    ('internal_index', re.compile(
        r'(?<![a-z0-9])(?:(?:r|q|c|rl|wr|tv)[-‐‑‒–—−_]?\d{2,}|'
        r'(?:m|a|b)[-‐‑‒–—−_]?(?:0[1-9]|1\d|2[0-5]))(?![a-z0-9])|'
        r'(?:问题|风险|意见|决策|批注|底稿|核验)(?:编号|索引|id|映射)[:#]?[a-z-]*\d+')),
    ('document_filename', re.compile(r'\.(?:docx?|pdf|xlsx?|pptx?|md|html?)(?:$|[^a-z0-9])')),
    ('private_path_or_link', re.compile(
        r'(?:https?://|file://|sandbox:|codex://|project-file:|library-file:|/users/|/home/|'
        r'[a-z]:[\\/]|~/|\\\\[a-z0-9]|docs\.google\.com/|notion\.(?:so|site)/|sharepoint\.com/)')),
)


def privacy_findings(text):
    """Return rule codes; normalize fullwidth/spacing without altering input."""
    normalized = unicodedata.normalize('NFKC', text).casefold()
    visible = re.sub(r'[\u200b-\u200d\ufeff]+', '', normalized)
    compact = re.sub(r'\s+', '', visible)
    return [code for code, pattern in RULES if pattern.search(visible) or pattern.search(compact)]


def require_review_privacy(text, label='新增审阅文字'):
    codes = privacy_findings(text)
    if codes:
        raise ValueError(f'{label}违反Word审阅隐私铁律，请删除文件指向、链接或内部编号并就地写清意见（{", ".join(codes)}）')
