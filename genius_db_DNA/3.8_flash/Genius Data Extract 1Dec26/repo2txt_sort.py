import re

with open("Genius_DNA_Extraction.txt", "r", encoding="utf-8") as f:
    text = f.read()

header, body = text.split("File Contents:\n---\n", 1)
blocks = re.split(r"(?=\nFile: )", body.strip())
blocks.sort(key=lambda b: b.strip().splitlines()[0])

with open("Genius_DNA_Extraction_ordered.txt", "w", encoding="utf-8") as f:
    f.write(
        header
        + "File Contents:\n---\n\n"
        + "\n\n".join(b.strip() for b in blocks)
        + "\n"
    )
