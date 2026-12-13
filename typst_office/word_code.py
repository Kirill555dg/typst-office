"""Match Typst block raw elements to visible Code tags before Word export."""
from collections import defaultdict


def _signature(rows):
    # PDFium collapses consecutive spaces. Compare the words on each logical
    # line, including empty lines, without inventing spaces from glyph gaps.
    return tuple(tuple(row.split()) for row in rows)


def match_code(blocks, query):
    """Return id(Code) -> displayed source with Typst's own tab expansion."""
    sources = defaultdict(list)
    for item in query:
        if item.get("func") == "raw" and item.get("block"):
            rows = [line["text"] for line in item["lines"]]
            sources[_signature(rows)].append("\n".join(rows))

    visible = defaultdict(list)
    for block in blocks:
        for code in block.walk("Code"):
            rows = ["".join(piece.text for piece in line.pieces) for line in code.walk("P")]
            if rows:  # Inline raw has no P children.
                visible[_signature(rows)].append(code)

    result = {}
    for key, nodes in visible.items():
        choices = sources[key]
        # Hidden raw can appear only in the query. A show rule can also
        # produce nested Code wrappers for one listing. Never guess indentation.
        if len(choices) != len(nodes):
            if len(set(choices)) != 1:
                raise ValueError(f"С. {nodes[0].page + 1}. Не удалось сопоставить код с исходником Typst.")
            choices = [choices[0]] * len(nodes)
        for node, source in zip(nodes, choices, strict=True):
            result[id(node)] = source
    return result
