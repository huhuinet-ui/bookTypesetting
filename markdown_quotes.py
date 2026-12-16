"""Read explicitly marked Markdown quote paragraphs without guessing prose."""
import re

QUOTE_RE = re.compile(r'^> ?(.*)$')


def read_quote(lines, start):
    match = QUOTE_RE.match(lines[start])
    if match is None:
        return None
    values = []
    next_line = start
    while next_line < len(lines):
        match = QUOTE_RE.match(lines[next_line])
        if match is None:
            break
        next_line += 1
        text = match.group(1)
        if not text.strip():
            break
        # Word's Shift+Enter stays a line break inside the same quote paragraph.
        following = QUOTE_RE.match(lines[next_line]) if next_line < len(lines) else None
        values.append(re.sub(r'\\$', '', text) if following and following.group(1).strip() else text)
    return '\n'.join(values), next_line
