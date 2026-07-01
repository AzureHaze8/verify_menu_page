import json
import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl


SECTION_MAP = {
    "\u7d20\u83dc\u533a": "vegetables",
    "\u8364\u83dc\u533a": "protein",
    "\u4e3b\u98df\u533a": "staple",
}
HTML_PATH = Path("index.html")


def merged_value(ws, row, col):
    value = ws.cell(row, col).value
    if value is not None:
        return value

    for merged_range in ws.merged_cells.ranges:
        if ws.cell(row, col).coordinate in merged_range:
            return ws.cell(merged_range.min_row, merged_range.min_col).value

    return None


def parse_excel_menu():
    workbook_path = next(path for path in Path(".").glob("*.xlsx") if not path.name.startswith("~$"))
    workbook = openpyxl.load_workbook(workbook_path, data_only=True)
    worksheet = workbook.active

    items = []
    for row in range(2, worksheet.max_row + 1):
        section_label = merged_value(worksheet, row, 1)
        ingredient = merged_value(worksheet, row, 2)
        dish = worksheet.cell(row, 3).value
        seasoning = worksheet.cell(row, 4).value
        steps = worksheet.cell(row, 5).value

        if section_label not in SECTION_MAP or not ingredient or not dish:
            continue

        ingredient = str(ingredient).strip()
        dish = str(dish).strip()
        items.append(
            {
                "section": SECTION_MAP[section_label],
                "ingredient": ingredient,
                "dish": dish,
                "name": f"{ingredient}-{dish}",
                "seasoning": "" if seasoning is None else str(seasoning).strip(),
                "steps": "" if steps is None else str(steps).strip(),
            }
        )

    return items


def read_menu_data(html):
    match = re.search(r"const menuData\s*=\s*(\[.*?\]);\n\s*const sections", html, re.S)
    assert match, "menuData JSON block not found"
    return json.loads(match.group(1))


def update_html(expected_items):
    assert HTML_PATH.exists(), "index.html should exist"
    html = HTML_PATH.read_text(encoding="utf-8")
    json_text = json.dumps(expected_items, ensure_ascii=False, indent=6)
    json_text = "    " + "\n    ".join(json_text.splitlines())
    html, count = re.subn(
        r"    const menuData\s*=\s*\[.*?\];\n    const sections",
        lambda _match: f"    const menuData = {json_text};\n    const sections",
        html,
        count=1,
        flags=re.S,
    )
    assert count == 1, "menuData replacement failed"

    counts = Counter(item["section"] for item in expected_items)
    for section in ("vegetables", "protein", "staple"):
        pattern = f'(<span class="badge {section}">)[0-9]+([^<]*</span>)'
        html, count = re.subn(
            pattern,
            lambda match, value=counts[section]: f"{match.group(1)}{value}{match.group(2)}",
            html,
            count=1,
        )
        assert count == 1, f"badge replacement failed: {section}"

    HTML_PATH.write_text(html, encoding="utf-8")


def verify(expected_items):
    assert HTML_PATH.exists(), "index.html should exist"
    html = HTML_PATH.read_text(encoding="utf-8")
    for label in SECTION_MAP:
        assert label in html, f"missing section label: {label}"
    assert "drawOrder = ['vegetables', 'protein', 'staple']" in html

    items = read_menu_data(html)
    counts = Counter(item["section"] for item in items)
    expected_counts = Counter(item["section"] for item in expected_items)
    assert counts == expected_counts, {"html": counts, "excel": expected_counts}
    assert items == expected_items, "index.html menuData should match the Excel menu"

    for item in items:
        assert item["name"] == f'{item["ingredient"]}-{item["dish"]}', item
        assert item["seasoning"], item["name"]
        assert item["steps"], item["name"]

    assert "spinCurrent" in html
    assert "renderWheel" in html


expected = parse_excel_menu()
if "--update" in sys.argv:
    update_html(expected)
    print("menu page updated from Excel")

verify(expected)
print("menu page verification passed")
