"""Quotes frontmatter list items that YAML would otherwise misread (a ': ' inside, a leading quote).
Run on every product.md: python3 products/_build/fix_frontmatter.py
"""
import pathlib, re, sys
root = pathlib.Path(__file__).resolve().parents[1]
changed = []
for md in sorted(root.glob("*/product.md")):
    text = md.read_text()
    if not text.startswith("---"): continue
    head, sep, body = text[3:].partition("\n---")
    lines = head.split("\n"); out = []
    for ln in lines:
        m = re.match(r'^(\s*- )(.*)$', ln)
        if m and not re.match(r'^\s*- q:', ln):
            item = m.group(2).strip()
            needs = (": " in item or item.startswith(('"', "'")) or item.endswith(":") or " #" in item)
            already = re.fullmatch(r'"(?:[^"\\]|\\.)*"', item) is not None
            if needs and not already:
                item = '"' + item.strip('"').replace('\\', '\\\\').replace('"', '\\"') + '"'
                ln = m.group(1) + item
        out.append(ln)
    new = "---" + "\n".join(out) + sep + body
    if new != text:
        md.write_text(new); changed.append(md.parent.name)
print("fixed:", changed or "nothing")
