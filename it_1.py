#!/usr/bin/env python3
"""
Subnet Sorter - группирует подсети по иерархии вложенности.
Каждая группа (родительская подсеть + все вложенные) - отдельный лист в Excel.

Требования: Python >= 3.9, openpyxl (pip install openpyxl)

Использование:
    python subnet_sorter.py <input_file> [output_file.xlsx]

Формат входного файла - одна подсеть на строку:
    10.178.120.32/27
    10.178.120.64/26
    192.168.0.0/16

Если рядом с input_file (или в output_file.xlsx) существует лист
"уникальные подсети" - эти подсети автоматически исключаются из группировки.
"""

import sys
import ipaddress
from pathlib import Path
from collections import defaultdict
from typing import Dict, List, Optional, Set, Tuple

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


UNIQUE_SHEET = "уникальные подсети"

DEPTH_COLORS = [
    "D9EAD3",
    "C9DAF8",
    "FCE5CD",
    "EAD1DC",
    "FFF2CC",
]

if EXCEL_AVAILABLE:
    _THIN = Side(style="thin", color="888888")
    BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
else:
    BORDER = None


def parse_subnet(value: str) -> Optional[ipaddress.IPv4Network]:
    try:
        return ipaddress.ip_network(str(value).strip(), strict=False)
    except ValueError:
        return None


def cell_fill(hex_color: str):
    return PatternFill("solid", fgColor=hex_color)


def styled_cell(ws, row: int, col: int, value, bg: str,
                fg: str = "000000", bold: bool = False,
                halign: str = "center", valign: str = "center"):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, color=fg)
    c.fill = cell_fill(bg)
    c.alignment = Alignment(horizontal=halign, vertical=valign)
    c.border = BORDER
    return c


def load_subnets_txt(filepath: str) -> List[ipaddress.IPv4Network]:
    networks = []
    with open(filepath, "r", encoding="utf-8") as f:
        for lineno, raw in enumerate(f, 1):
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            net = parse_subnet(line.split()[-1])
            if net:
                networks.append(net)
            else:
                print("  [!] Строка {}: не удалось разобрать '{}', пропущено.".format(lineno, line))
    return networks


def load_unique_subnets_xlsx(xlsx_path: str) -> Tuple[Set[ipaddress.IPv4Network], Optional[str]]:
    empty: Tuple[Set, Optional[str]] = (set(), None)
    if not Path(xlsx_path).exists():
        return empty
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception as e:
        print("  [!] Не удалось открыть {}: {}".format(xlsx_path, e))
        return empty

    found_name = None
    for name in wb.sheetnames:
        if name.strip().lower() == UNIQUE_SHEET.lower():
            found_name = name
            break

    if not found_name:
        wb.close()
        return empty

    unique: Set[ipaddress.IPv4Network] = set()
    ws = wb[found_name]
    for row in ws.iter_rows(values_only=True):
        for cell_val in row:
            if cell_val is None:
                continue
            net = parse_subnet(str(cell_val))
            if net:
                unique.add(net)

    wb.close()
    print("  Найдено уникальных подсетей для исключения: {}  (лист '{}' в {})".format(
        len(unique), found_name, xlsx_path))
    return unique, found_name


def build_hierarchy(networks: List[ipaddress.IPv4Network]) -> Tuple[List, Dict, Dict]:
    sorted_nets = sorted(networks, key=lambda n: (n.prefixlen, n.network_address))
    parent_of: Dict = {}

    for net in sorted_nets:
        best = None
        for cand in sorted_nets:
            if cand != net and net.subnet_of(cand):
                if best is None or cand.prefixlen > best.prefixlen:
                    best = cand
        parent_of[net] = best

    children: Dict = defaultdict(list)
    roots: List = []
    for net, par in parent_of.items():
        if par is None:
            roots.append(net)
        else:
            children[par].append(net)

    return roots, children, parent_of


def get_descendants(net: ipaddress.IPv4Network, children: Dict) -> List:
    result = []
    for child in sorted(children.get(net, []), key=lambda n: (n.prefixlen, n.network_address)):
        result.append(child)
        result.extend(get_descendants(child, children))
    return result


def get_depth(net: ipaddress.IPv4Network, parent_of: Dict) -> int:
    depth, cur = 0, net
    while parent_of.get(cur) is not None:
        cur = parent_of[cur]
        depth += 1
    return depth


def build_groups(roots: List, children: Dict, parent_of: Dict) -> List[Dict]:
    groups = []
    for root in sorted(roots, key=lambda n: (n.prefixlen, n.network_address)):
        members = [root] + get_descendants(root, children)
        groups.append({"root": root, "members": members})
    return groups


def _copy_unique_sheet(wb_dst, source_xlsx: str, sheet_name: str):
    try:
        wb_src = openpyxl.load_workbook(source_xlsx, read_only=True, data_only=True)
        ws_src = wb_src[sheet_name]
        ws_copy = wb_dst.create_sheet(title=sheet_name)

        h = ws_copy.cell(row=1, column=1,
                         value="Уникальные подсети (исключены из группировки)")
        h.font = Font(bold=True, color="FFFFFF")
        h.fill = cell_fill("741B47")
        h.alignment = Alignment(horizontal="center")
        h.border = BORDER
        ws_copy.column_dimensions["A"].width = 30

        r = 2
        for row in ws_src.iter_rows(values_only=True):
            for v in row:
                if v is not None:
                    ws_copy.cell(row=r, column=1, value=v).border = BORDER
                    r += 1

        wb_src.close()
        print("  Лист '{}' скопирован в результирующий файл.".format(sheet_name))
    except Exception as e:
        print("  [!] Не удалось скопировать лист уникальных подсетей: {}".format(e))


def write_excel(groups: List[Dict], parent_of: Dict, output_path: str,
                excluded_nets: Set, source_xlsx: Optional[str],
                unique_sheet_name: Optional[str]):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 1. Лист "уникальные подсети" — первым
    if source_xlsx and unique_sheet_name and excluded_nets:
        _copy_unique_sheet(wb, source_xlsx, unique_sheet_name)

    # 2. Сводный лист
    ws_all = wb.create_sheet(title="Все подсети")
    ws_all.merge_cells("A1:F1")
    t = ws_all["A1"]
    t.value = "Сводная таблица всех подсетей"
    t.font = Font(bold=True, size=13, color="FFFFFF")
    t.fill = cell_fill("1C4587")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws_all.row_dimensions[1].height = 22

    for col, hdr in enumerate(
            ["#", "Группа (корень)", "Подсеть", "Prefix", "Broadcast", "Кол-во хостов"], 1):
        styled_cell(ws_all, 2, col, hdr, bg="1155CC", fg="FFFFFF", bold=True)

    global_row = 3
    for group in groups:
        root = group["root"]
        for net in group["members"]:
            depth = get_depth(net, parent_of)
            bg = DEPTH_COLORS[min(depth, len(DEPTH_COLORS) - 1)]
            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses
            vals = [global_row - 2, str(root), "  " * depth + str(net),
                    "/{}".format(net.prefixlen), str(net.broadcast_address), num_hosts]
            for col, val in enumerate(vals, 1):
                styled_cell(ws_all, global_row, col, val, bg=bg,
                            halign="left" if col in (2, 3) else "center")
            global_row += 1

    for col, w in zip("ABCDEF", [6, 22, 26, 10, 18, 16]):
        ws_all.column_dimensions[col].width = w

    # 3. Листы по группам
    for idx, group in enumerate(groups, 1):
        root, members = group["root"], group["members"]
        ws = wb.create_sheet(title=str(root).replace("/", "_")[:31])

        ws.merge_cells("A1:E1")
        t = ws["A1"]
        t.value = "Группа {}: {}".format(idx, root)
        t.font = Font(bold=True, size=13, color="FFFFFF")
        t.fill = cell_fill("274E13")
        t.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        for col, hdr in enumerate(
                ["#", "Подсеть", "Маска (prefix)", "Broadcast", "Кол-во хостов"], 1):
            styled_cell(ws, 2, col, hdr, bg="38761D", fg="FFFFFF", bold=True)

        for row_i, net in enumerate(members, 1):
            depth = get_depth(net, parent_of)
            bg = DEPTH_COLORS[min(depth, len(DEPTH_COLORS) - 1)]
            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses
            vals = [row_i, "  " * depth + str(net),
                    "/{}  ({})".format(net.prefixlen, net.netmask),
                    str(net.broadcast_address), num_hosts]
            for col, val in enumerate(vals, 1):
                styled_cell(ws, row_i + 2, col, val, bg=bg,
                            halign="left" if col == 2 else "center")

        for col, w in zip("ABCDE", [6, 26, 22, 18, 16]):
            ws.column_dimensions[col].width = w

    wb.save(output_path)
    print("  Excel сохранён: {}".format(output_path))


def print_groups(groups: List[Dict], parent_of: Dict, txt_path: Optional[str] = None):
    lines = []
    sep = "=" * 64
    for idx, group in enumerate(groups, 1):
        root = group["root"]
        lines += [sep, "ГРУППА {}: {}".format(idx, root), sep,
                  "  {:<4} {:<24} {:<20} {:<18} Хостов".format("#", "Подсеть", "Маска", "Broadcast"),
                  "  {} {} {} {} ------".format("-" * 4, "-" * 24, "-" * 20, "-" * 18)]
        for i, net in enumerate(group["members"], 1):
            depth = get_depth(net, parent_of)
            num_hosts = net.num_addresses - 2 if net.prefixlen < 31 else net.num_addresses
            lines.append(
                "  {:<4} {:<24} /{:<3}({})  {:<18} {}".format(
                    i, "  " * depth + str(net),
                    net.prefixlen, net.netmask,
                    str(net.broadcast_address), num_hosts)
            )
        lines.append("")
    output = "\n".join(lines)
    print(output)
    if txt_path:
        Path(txt_path).write_text(output, encoding="utf-8")
        print("  Текстовый отчёт: {}".format(txt_path))


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = str(sys.argv[2]) if len(sys.argv) > 2 else (
        Path(input_file).stem + ("_grouped.xlsx" if EXCEL_AVAILABLE else "_grouped.txt")
    )

    # Ищем лист "уникальные подсети"
    excluded_nets: Set[ipaddress.IPv4Network] = set()
    source_xlsx: Optional[str] = None
    unique_sheet_name: Optional[str] = None

    candidates = []
    if str(output_file).endswith(".xlsx"):
        candidates.append(str(output_file))
    candidates.append(str(Path(input_file).with_suffix(".xlsx")))
    for sibling in sorted(Path(input_file).parent.glob("*.xlsx")):
        candidates.append(str(sibling))

    for candidate in candidates:
        nets, sheet_name = load_unique_subnets_xlsx(candidate)
        if nets:
            excluded_nets = nets
            source_xlsx = candidate
            unique_sheet_name = sheet_name
            print("  Файл с исключениями: {}".format(candidate))
            break

    if not excluded_nets:
        print("  Лист 'уникальные подсети' не найден — исключений не будет.")

    print("\nЧитаем: {}".format(input_file))
    all_networks = load_subnets_txt(input_file)
    print("  Всего подсетей: {}".format(len(all_networks)))

    if excluded_nets:
        networks = [n for n in all_networks if n not in excluded_nets]
        print("  Исключено:      {}".format(len(all_networks) - len(networks)))
        print("  К группировке: {}".format(len(networks)))
    else:
        networks = all_networks

    if not networks:
        print("  Нет подсетей для обработки.")
        sys.exit(0)

    print("Строим иерархию...")
    roots, children, parent_of = build_hierarchy(networks)
    groups = build_groups(roots, children, parent_of)
    print("  Групп: {}".format(len(groups)))

    if str(output_file).endswith(".xlsx"):
        if not EXCEL_AVAILABLE:
            print("  Установите openpyxl: pip install openpyxl")
            print_groups(groups, parent_of, str(output_file).replace(".xlsx", ".txt"))
        else:
            print("Генерируем: {}".format(output_file))
            write_excel(groups, parent_of, str(output_file),
                        excluded_nets, source_xlsx, unique_sheet_name)
            print_groups(groups, parent_of)
    else:
        print_groups(groups, parent_of, str(output_file))


if __name__ == "__main__":
    main()
