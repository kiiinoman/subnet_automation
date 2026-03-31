#!/usr/bin/env python3
"""
Subnet Sorter - группирует подсети по иерархии вложенности.
Каждая группа (родительская подсеть + все вложенные) - отдельный лист в Excel.

Использование:
    python subnet_sorter.py <input_file> [output_file.xlsx]

Формат входного файла - одна подсеть на строку:
    10.178.120.32/27
    10.178.120.64/26
    192.168.0.0/16
    ...
"""

import sys
import ipaddress
from pathlib import Path
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


def load_subnets(filepath: str) -> list[ipaddress.IPv4Network]:
    """Загружает подсети из файла."""
    networks = []
    with open(filepath, "r", encoding="utf-8") as f:
        for line_num, line in enumerate(f, 1):
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            # Берём только часть с подсетью (если строка содержит доп. данные)
            parts = line.split()
            subnet_str = parts[-1] if parts else ""
            try:
                net = ipaddress.ip_network(subnet_str, strict=False)
                networks.append(net)
            except ValueError:
                print(f"  [!] Строка {line_num}: не удалось разобрать '{subnet_str}', пропускаем.")
    return networks


def build_hierarchy(networks: list[ipaddress.IPv4Network]) -> dict:
    """
    Строит иерархию вложенности подсетей.
    Возвращает словарь: parent_net -> [child_nets]
    Подсети без родителя помещаются в группу None.
    """
    # Сортируем по префиксу (от наибольшей сети к наименьшей)
    sorted_nets = sorted(networks, key=lambda n: (n.prefixlen, n.network_address))

    # Для каждой подсети найдём ближайшего родителя
    parent_of = {}  # net -> direct_parent или None

    for i, net in enumerate(sorted_nets):
        parent_of[net] = None
        # Ищем наиближайшего родителя среди уже обработанных
        best_parent = None
        for candidate in sorted_nets:
            if candidate == net:
                continue
            if net.subnet_of(candidate):
                # candidate содержит net
                if best_parent is None or candidate.prefixlen > best_parent.prefixlen:
                    best_parent = candidate
        parent_of[net] = best_parent

    # Строим дерево: только прямые родители верхнего уровня
    # Группа = корневая подсеть + все её потомки
    children = defaultdict(list)
    roots = []

    for net, parent in parent_of.items():
        if parent is None:
            roots.append(net)
        else:
            children[parent].append(net)

    return roots, children, parent_of


def get_all_descendants(net, children: dict) -> list[ipaddress.IPv4Network]:
    """Рекурсивно собирает всех потомков подсети."""
    result = []
    for child in sorted(children.get(net, []), key=lambda n: (n.prefixlen, n.network_address)):
        result.append(child)
        result.extend(get_all_descendants(child, children))
    return result


def get_depth(net, parent_of: dict) -> int:
    """Возвращает глубину вложенности подсети (0 = корень)."""
    depth = 0
    current = net
    while parent_of.get(current) is not None:
        current = parent_of[current]
        depth += 1
    return depth


def build_groups(roots, children, parent_of) -> list[dict]:
    """
    Формирует список групп.
    Каждая группа: {'root': net, 'members': [net, ...]}
    """
    groups = []
    for root in sorted(roots, key=lambda n: (n.prefixlen, n.network_address)):
        members = [root] + get_all_descendants(root, children)
        groups.append({"root": root, "members": members})
    return groups


# ──────────────────────────────────────────────────────────────────────────────
# Вывод в Excel
# ──────────────────────────────────────────────────────────────────────────────

COLORS = [
    "D9EAD3",  # light green  — depth 0
    "C9DAF8",  # light blue   — depth 1
    "FCE5CD",  # light orange — depth 2
    "EAD1DC",  # light pink   — depth 3
    "FFF2CC",  # light yellow — depth 4
]

THIN = Side(style="thin", color="888888")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def col_fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def write_excel(groups: list[dict], parent_of: dict, output_path: str):
    wb = openpyxl.Workbook()
    # Удаляем дефолтный лист
    wb.remove(wb.active)

    for idx, group in enumerate(groups, 1):
        root = group["root"]
        members = group["members"]

        # Название листа — адрес корневой подсети (слэш заменяем на _)
        sheet_name = str(root).replace("/", "_")[:31]  # Excel limit 31 char
        ws = wb.create_sheet(title=sheet_name)

        # ── Заголовок листа ──────────────────────────────────────────────────
        ws.merge_cells("A1:E1")
        title_cell = ws["A1"]
        title_cell.value = f"Группа {idx}: {root}"
        title_cell.font = Font(bold=True, size=13, color="FFFFFF")
        title_cell.fill = col_fill("274E13")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        # ── Заголовки колонок ─────────────────────────────────────────────────
        headers = ["#", "Подсеть", "Маска (prefix)", "Broadcast", "Кол-во хостов"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=col, value=h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = col_fill("38761D")
            cell.alignment = Alignment(horizontal="center")
            cell.border = BORDER

        # ── Данные ────────────────────────────────────────────────────────────
        for row_i, net in enumerate(members, 1):
            depth = get_depth(net, parent_of)
            fill_color = COLORS[min(depth, len(COLORS) - 1)]
            indent = "  " * depth

            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses

            values = [
                row_i,
                indent + str(net),
                f"/{net.prefixlen}  ({net.netmask})",
                str(net.broadcast_address),
                num_hosts,
            ]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row_i + 2, column=col, value=val)
                cell.fill = col_fill(fill_color)
                cell.alignment = Alignment(horizontal="left" if col == 2 else "center",
                                           vertical="center")
                cell.border = BORDER

        # ── Ширина колонок ───────────────────────────────────────────────────
        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 26
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 18
        ws.column_dimensions["E"].width = 16

    # ── Сводный лист "Все подсети" ──────────────────────────────────────────
    ws_all = wb.create_sheet(title="Все подсети", index=0)
    ws_all.merge_cells("A1:F1")
    hdr = ws_all["A1"]
    hdr.value = "Сводная таблица всех подсетей"
    hdr.font = Font(bold=True, size=13, color="FFFFFF")
    hdr.fill = col_fill("1C4587")
    hdr.alignment = Alignment(horizontal="center", vertical="center")
    ws_all.row_dimensions[1].height = 22

    col_headers = ["#", "Группа (корень)", "Подсеть", "Prefix", "Broadcast", "Кол-во хостов"]
    for c, h in enumerate(col_headers, 1):
        cell = ws_all.cell(row=2, column=c, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = col_fill("1155CC")
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

    global_row = 3
    for idx, group in enumerate(groups, 1):
        root = group["root"]
        for net in group["members"]:
            depth = get_depth(net, parent_of)
            fill_color = COLORS[min(depth, len(COLORS) - 1)]
            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses
            row_vals = [global_row - 2, str(root), "  " * depth + str(net),
                        f"/{net.prefixlen}", str(net.broadcast_address), num_hosts]
            for c, v in enumerate(row_vals, 1):
                cell = ws_all.cell(row=global_row, column=c, value=v)
                cell.fill = col_fill(fill_color)
                cell.alignment = Alignment(horizontal="left" if c in (2, 3) else "center")
                cell.border = BORDER
            global_row += 1

    ws_all.column_dimensions["A"].width = 6
    ws_all.column_dimensions["B"].width = 22
    ws_all.column_dimensions["C"].width = 26
    ws_all.column_dimensions["D"].width = 10
    ws_all.column_dimensions["E"].width = 18
    ws_all.column_dimensions["F"].width = 16

    wb.save(output_path)
    print(f"  ✅ Excel сохранён: {output_path}")


# ──────────────────────────────────────────────────────────────────────────────
# Вывод в консоль / текстовый файл
# ──────────────────────────────────────────────────────────────────────────────

def print_groups(groups: list[dict], parent_of: dict, output_txt: str | None = None):
    lines = []
    sep = "=" * 60

    for idx, group in enumerate(groups, 1):
        root = group["root"]
        lines.append(sep)
        lines.append(f"ГРУППА {idx}: {root}")
        lines.append(sep)
        lines.append(f"  {'#':<4} {'Подсеть':<22} {'Маска':<18} {'Broadcast':<18} Хостов")
        lines.append(f"  {'-'*4} {'-'*22} {'-'*18} {'-'*18} ------")
        for i, net in enumerate(group["members"], 1):
            depth = get_depth(net, parent_of)
            indent = "  " * depth
            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses
            lines.append(
                f"  {i:<4} {indent + str(net):<22} /{net.prefixlen:<4} ({net.netmask}){'':<6}"
                f" {str(net.broadcast_address):<18} {num_hosts}"
            )
        lines.append("")

    output = "\n".join(lines)
    print(output)

    if output_txt:
        Path(output_txt).write_text(output, encoding="utf-8")
        print(f"  ✅ Текстовый отчёт сохранён: {output_txt}")


# ──────────────────────────────────────────────────────────────────────────────
# main
# ──────────────────────────────────────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None

    # Определяем формат вывода
    if output_file is None:
        output_file = Path(input_file).stem + "_grouped.xlsx" if EXCEL_AVAILABLE else Path(input_file).stem + "_grouped.txt"

    print(f"\n📂 Читаем файл: {input_file}")
    networks = load_subnets(input_file)
    print(f"  Загружено подсетей: {len(networks)}")

    if not networks:
        print("  Нет подсетей для обработки.")
        sys.exit(0)

    print("🔍 Строим иерархию...")
    roots, children, parent_of = build_hierarchy(networks)
    groups = build_groups(roots, children, parent_of)
    print(f"  Найдено групп (корневых подсетей): {len(groups)}")

    if output_file.endswith(".xlsx"):
        if not EXCEL_AVAILABLE:
            print("  ⚠️  openpyxl не установлен. Установите: pip install openpyxl")
            txt_out = output_file.replace(".xlsx", ".txt")
            print_groups(groups, parent_of, txt_out)
        else:
            print(f"📊 Генерируем Excel: {output_file}")
            write_excel(groups, parent_of, output_file)
            print_groups(groups, parent_of)
    else:
        print_groups(groups, parent_of, output_file)


if __name__ == "__main__":
    main()
