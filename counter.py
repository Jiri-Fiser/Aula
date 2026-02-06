from collections import Counter
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX


def color_key(cell):
    """
    Vrátí normalizovanou barvu pozadí buňky,
    nebo None pokud buňka nemá skutečnou výplň.
    """
    fill = cell.fill

    # žádná výplň
    if fill is None or fill.patternType is None:
        return None

    color = fill.start_color

    if color is None:
        return None

    # RGB barva
    if color.type == "rgb" and color.rgb:
        if color.rgb == "00000000" or color.rgb == "FFFFFFFF":  # Excel default + white
            return None
        return color.rgb

    # indexed barva
    if color.type == "indexed" and color.indexed is not None:
        return f"indexed:{COLOR_INDEX[color.indexed]}"

    # theme barva
    if color.type == "theme":
        return f"theme:{color.theme}"

    return None


def count_background_colors(filename: str):
    wb = load_workbook(filename, data_only=True)
    ws = wb["List1"]

    counts = Counter()

    for row in ws.iter_rows():
        for cell in row:
            key = color_key(cell)
            if key is not None:
                counts[key] += 1

    return counts


if __name__ == "__main__":
    stats = count_background_colors("Aula místa.xlsx")

    print("Výskyty barev pozadí:")
    for color, count in stats.most_common():
        print(f"{color:>15} : {count}")

