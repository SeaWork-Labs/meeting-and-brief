"""正式提交稿文本清洗：内部证据链保留在 Markdown，不进入对外 Word。"""
import re

EVIDENCE_LABEL = re.compile(r"【(?:实证|估算|常识)(?:｜[^】]*)?】")
SOURCE_TOKEN = re.compile(r"\[source:\s*[^\]]+\]", re.IGNORECASE)


def formal_text(value):
    """移除证据三态、逐字稿时间戳及 source token，不改变其余业务文字。"""
    text = "" if value is None else str(value)
    text = EVIDENCE_LABEL.sub("", text)
    text = SOURCE_TOKEN.sub("", text)
    # 仅清理标注移除后遗留的空白，不合并业务换行。
    return "\n".join(re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()).strip()
