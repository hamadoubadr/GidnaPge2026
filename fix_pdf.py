"""Fix the clean_md function to handle more Unicode characters."""

with open('main_app.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

# Lines 79-86 (0-indexed: 78-85) contain the replacements dict + return
# Replace them with expanded version
new_lines = [
    "        replacements = {\n",
    "            '\u2022': '-', '\u2705': '[OK]', '\u274c': '[X]',\n",
    "            '\u2018': \"'\", '\u2019': \"'\", '\u201c': '\"', '\u201d': '\"',\n",
    "            '\u0152': 'OE', '\u0153': 'oe', '\u2026': '...', '\u2013': '-', '\u2014': '-',\n",
    "            '\u2264': '<=', '\u2265': '>=', '\u221a': 'V/', '\u2248': '~', '\u00d7': 'x',\n",
    "            '\u2192': '->', '\u25a0': '-', '\u25a1': '-', '\u25aa': '-',\n",
    "            '\u00b1': '+/-', '\u00f7': '/', '\u2260': '!=',\n",
    "        }\n",
    "        for old, new in replacements.items():\n",
    "            text = text.replace(old, new)\n",
    "        text = text.encode('latin-1', 'replace').decode('latin-1')\n",
    "        return text.strip()\n",
]

# Replace lines 79-86 (0-indexed 78-85)
lines[78:86] = new_lines

with open('main_app.py', 'w', encoding='utf-8') as f:
    f.writelines(lines)

print("SUCCESS: clean_md updated with expanded Unicode replacements + latin-1 fallback")
