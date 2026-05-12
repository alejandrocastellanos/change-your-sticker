"""
Optimizador de Intercambio de Láminas Panini
=============================================
Usa Programación Lineal Entera (ILP) para encontrar el intercambio óptimo
y justo entre participantes, maximizando el total de láminas intercambiadas
mientras mantiene el balance (cada uno da = recibe).
"""

import re
import datetime
from pathlib import Path
from collections import defaultdict

import openpyxl
from pulp import (
    LpProblem, LpMaximize, LpVariable, LpBinary, LpInteger,
    lpSum, LpStatus, value
)

# ============================================================================
# 1. PARSING DEL EXCEL
# ============================================================================

EXCEL_PATH = Path(__file__).parent / "Album Panini.xlsx"


def parse_sticker_cell(cell_value, team_prefix):
    """
    Parsea una celda de faltantes/repetidas y retorna un set de sticker IDs.
    Maneja: strings con comas, números sueltos, fechas (Excel bug), '-', None,
    y sub-secciones con '|' (ej: '🏆: 1, 4 | 🌎: 5, 7').
    """
    if cell_value is None or cell_value == '-' or cell_value == '':
        return set()

    # Si Excel lo interpretó como número
    if isinstance(cell_value, (int, float)):
        num = int(cell_value)
        if num == 0:
            return set()
        return {f"{team_prefix}_{num}"}

    # Si Excel lo interpretó como fecha (ej: "1, 2" → datetime)
    if isinstance(cell_value, datetime.datetime):
        # Extraer día y mes como posibles números de sticker
        numbers = []
        d, m, y = cell_value.day, cell_value.month, cell_value.year
        # Heurística: si el año es > 2025, probablemente son números mezclados
        # Los números reales de stickers van de 1 a ~20
        candidates = [d, m]
        if y > 2000:
            # El año podría contener info: 2003 → "2, 0, 0, 3" o "2003"
            # Extraer dígitos significativos del año como posibles stickers
            year_str = str(y)
            # Interpretaciones comunes de Excel para listas de números:
            # "1, 2" → date(year=current, month=2, day=1)  
            # "1, 3, 6, 10" → date(2006, 10, 13)... no tiene sentido
            # Mejor: tratar mes y día como stickers separados
            pass
        for n in candidates:
            if 0 < n <= 20:
                numbers.append(n)
        # Si hay un año inusual, intentar extraer más números
        if y != datetime.datetime.now().year and y > 100:
            # Intentar descomponer el año: 2003 → [20, 03] o [2, 3]
            y_str = str(y)
            # Interpretar como pares: primeros 2 dígitos, últimos 2
            first = int(y_str[:2]) if len(y_str) == 4 else None
            last = int(y_str[2:]) if len(y_str) == 4 else None
            if first and 0 < first <= 20:
                numbers.append(first)
            if last and 0 < last <= 20:
                numbers.append(last)
        return {f"{team_prefix}_{n}" for n in numbers if n > 0}

    # String normal
    text = str(cell_value).strip()
    if text == '-' or text == '':
        return set()

    stickers = set()

    # Manejar sub-secciones con '|' (ej: '🏆: 1, 4 | 🌎: 5, 7 | 📜: 17')
    if '|' in text:
        sections = text.split('|')
        for section in sections:
            section = section.strip()
            # Extraer sub-prefijo si existe (ej: '🏆: 1, 4')
            if ':' in section:
                sub_prefix, nums_str = section.split(':', 1)
                sub_prefix = sub_prefix.strip()
                # Crear un sub-prefix combinado
                sub_team = f"{team_prefix}_{sub_prefix}"
            else:
                sub_team = team_prefix
                nums_str = section

            numbers = re.findall(r'\d+', nums_str)
            for n in numbers:
                stickers.add(f"{sub_team}_{n}")
    elif ':' in text and any(emoji in text for emoji in ['🏆', '🌎', '📜']):
        # Single sub-section sin '|'
        sub_prefix, nums_str = text.split(':', 1)
        sub_team = f"{team_prefix}_{sub_prefix.strip()}"
        numbers = re.findall(r'\d+', nums_str)
        for n in numbers:
            stickers.add(f"{sub_team}_{n}")
    else:
        # Lista simple de números separados por comas
        numbers = re.findall(r'\d+', text)
        for n in numbers:
            stickers.add(f"{team_prefix}_{n}")

    return stickers


def normalize_team_name(raw_name):
    """Normaliza el nombre del equipo para usar como prefijo consistente."""
    if raw_name is None:
        return None
    # Remover emojis de banderas y espacios extra, quedarse con código base
    name = raw_name.strip()
    # Extraer las primeras letras/códigos antes del emoji
    # Ej: 'MEX 🇲🇽' → 'MEX', 'FWC 🏆 / 🌎 / 📜' → 'FWC'
    match = re.match(r'^([A-Za-z/\s]+)', name)
    if match:
        return match.group(1).strip().replace(' ', '_').replace('/', '_')
    return name


def load_participants(excel_path=None):
    """
    Carga el Excel y retorna un dict:
    {participant_name: {'needs': set(), 'swaps': set()}}
    """
    if excel_path is None:
        excel_path = EXCEL_PATH

    wb = openpyxl.load_workbook(str(excel_path), data_only=True)
    participants = {}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        needs = set()
        swaps = set()

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
            if row[0] is None:
                continue

            team_raw = str(row[0]).strip()
            if not team_raw or team_raw.lower().startswith('equipo'):
                continue

            team_prefix = normalize_team_name(team_raw)
            if team_prefix is None:
                continue

            # Columna B = faltantes (needs), Columna C = repetidas (swaps)
            cell_needs = row[1] if len(row) > 1 else None
            cell_swaps = row[2] if len(row) > 2 else None

            needs.update(parse_sticker_cell(cell_needs, team_prefix))
            swaps.update(parse_sticker_cell(cell_swaps, team_prefix))

        participants[sheet_name] = {'needs': needs, 'swaps': swaps}

    wb.close()
    return participants


# ============================================================================
# 2. MODELO ILP - INTERCAMBIO ÓPTIMO Y JUSTO
# ============================================================================

def optimize_exchanges(participants):
    """
    Resuelve el problema de intercambio óptimo usando ILP.
    
    Variables: x[i][j][s] = 1 si participante i da sticker s a participante j
    
    Restricciones:
    - i solo puede dar s si s está en swaps[i]
    - j solo puede recibir s si s está en needs[j]
    - Cada sticker s de i se da a máximo 1 persona
    - Balance: total_dado[i] == total_recibido[i] para todo i
    - Fairness: minimizar la diferencia entre el que más recibe y el que menos
    
    Objetivo: Maximizar total de intercambios + bonus por equidad
    """
    names = list(participants.keys())
    n = len(names)

    # Construir posibles intercambios
    # possible[i][j] = stickers que i puede dar a j
    possible = defaultdict(lambda: defaultdict(set))
    for i, name_i in enumerate(names):
        for j, name_j in enumerate(names):
            if i == j:
                continue
            # Stickers que i tiene de sobra Y j necesita
            can_give = participants[name_i]['swaps'] & participants[name_j]['needs']
            if can_give:
                possible[i][j] = can_give

    # Crear modelo
    model = LpProblem("Panini_Exchange", LpMaximize)

    # Variables de decisión: x[i][j][s] binaria
    x = {}
    for i in range(n):
        for j in range(n):
            if i == j:
                continue
            for s in possible[i][j]:
                x[(i, j, s)] = LpVariable(f"x_{i}_{j}_{s}", cat=LpBinary)

    if not x:
        print("⚠️  No hay intercambios posibles entre los participantes.")
        return [], participants

    # Variable auxiliar para fairness: min_trades (el mínimo que recibe alguien)
    min_trades = LpVariable("min_trades", lowBound=0, cat=LpInteger)

    # Total de intercambios
    total_exchanges = lpSum(x.values())

    # Objetivo: maximizar total + bonus por equidad (peso alto al mínimo)
    model += total_exchanges + n * min_trades, "Maximize_Total_and_Fairness"

    # Restricción: cada sticker s de participante i se da a máximo 1 persona
    sticker_given_by = defaultdict(list)  # (i, s) → list of variables
    for (i, j, s), var in x.items():
        sticker_given_by[(i, s)].append(var)

    for (i, s), vars_list in sticker_given_by.items():
        model += lpSum(vars_list) <= 1, f"give_once_{i}_{s}"

    # Restricción: cada sticker s es recibido por j máximo 1 vez
    sticker_received_by = defaultdict(list)  # (j, s) → list of variables
    for (i, j, s), var in x.items():
        sticker_received_by[(j, s)].append(var)

    for (j, s), vars_list in sticker_received_by.items():
        model += lpSum(vars_list) <= 1, f"recv_once_{j}_{s}"

    # Restricción de balance: dado[i] == recibido[i]
    for i in range(n):
        given_by_i = [x[(i, j, s)] for (ii, j, s) in x if ii == i]
        received_by_i = [x[(j, i, s)] for (j, ii, s) in x if ii == i]

        if given_by_i or received_by_i:
            model += (
                lpSum(given_by_i) == lpSum(received_by_i),
                f"balance_{names[i]}"
            )

    # Restricción de fairness: min_trades <= recibido[i] para todo i
    for i in range(n):
        received_by_i = [x[(j, i, s)] for (j, ii, s) in x if ii == i]
        if received_by_i:
            model += min_trades <= lpSum(received_by_i), f"fairness_{names[i]}"
        else:
            model += min_trades <= 0, f"fairness_no_recv_{names[i]}"

    # Resolver
    print("🔄 Resolviendo modelo de optimización...")
    print(f"   Variables: {len(x)}")
    print(f"   Participantes: {', '.join(names)}")
    print()

    from pulp import PULP_CBC_CMD
    model.solve(PULP_CBC_CMD(msg=0))

    print(f"   Estado: {LpStatus[model.status]}")
    print(f"   Total intercambios: {int(value(total_exchanges))}")
    print(f"   Mínimo por participante: {int(value(min_trades))}")
    print()

    # Extraer solución
    exchanges = []
    for (i, j, s), var in x.items():
        if value(var) and value(var) > 0.5:
            exchanges.append({
                'from': names[i],
                'to': names[j],
                'sticker': s
            })

    return exchanges, participants


# ============================================================================
# 3. REPORTE
# ============================================================================

def print_report(exchanges, participants):
    """Imprime un reporte detallado de los intercambios."""
    names = list(participants.keys())

    print("=" * 70)
    print("📋 REPORTE DE INTERCAMBIOS ÓPTIMOS")
    print("=" * 70)

    if not exchanges:
        print("\n⚠️  No se encontraron intercambios posibles.")
        return

    # Estadísticas por participante
    stats = {name: {'given': 0, 'received': 0, 'gives_to': defaultdict(list),
                    'receives_from': defaultdict(list)} for name in names}

    for ex in exchanges:
        stats[ex['from']]['given'] += 1
        stats[ex['to']]['received'] += 1
        stats[ex['from']]['gives_to'][ex['to']].append(ex['sticker'])
        stats[ex['to']]['receives_from'][ex['from']].append(ex['sticker'])

    # Resumen por participante
    print("\n📊 RESUMEN POR PARTICIPANTE:")
    print("-" * 50)
    for name in names:
        s = stats[name]
        total_needs = len(participants[name]['needs'])
        total_swaps = len(participants[name]['swaps'])
        pct = (s['received'] / total_needs * 100) if total_needs > 0 else 0
        print(f"\n  👤 {name}:")
        print(f"     Faltantes totales: {total_needs} | Repetidas totales: {total_swaps}")
        print(f"     Da: {s['given']} láminas | Recibe: {s['received']} láminas")
        print(f"     Completa {pct:.1f}% de sus faltantes con estos intercambios")

    # Detalle de intercambios por par
    print("\n\n🔄 DETALLE DE INTERCAMBIOS:")
    print("-" * 50)

    pairs_shown = set()
    for name_a in names:
        for name_b in names:
            if name_a == name_b:
                continue
            pair = tuple(sorted([name_a, name_b]))
            if pair in pairs_shown:
                continue
            pairs_shown.add(pair)

            a_to_b = stats[name_a]['gives_to'].get(name_b, [])
            b_to_a = stats[name_b]['gives_to'].get(name_a, [])

            if not a_to_b and not b_to_a:
                continue

            print(f"\n  🤝 {name_a} ↔ {name_b}:")
            if a_to_b:
                stickers_str = ', '.join(sorted(a_to_b))
                print(f"     {name_a} → {name_b}: [{len(a_to_b)}] {stickers_str}")
            if b_to_a:
                stickers_str = ', '.join(sorted(b_to_a))
                print(f"     {name_b} → {name_a}: [{len(b_to_a)}] {stickers_str}")

    # Resumen final
    total = len(exchanges)
    print(f"\n\n{'=' * 70}")
    print(f"✅ TOTAL: {total} láminas intercambiadas ({total // 2} intercambios bilaterales equiv.)")
    print(f"{'=' * 70}")

    # Láminas que quedan sin resolver
    print("\n\n📌 LÁMINAS AÚN FALTANTES (no resueltas por intercambio):")
    print("-" * 50)
    for name in names:
        received_stickers = {ex['sticker'] for ex in exchanges if ex['to'] == name}
        remaining = participants[name]['needs'] - received_stickers
        if remaining:
            print(f"  {name}: {len(remaining)} láminas aún faltantes")


# ============================================================================
# 4. EXPORTAR A EXCEL
# ============================================================================

def export_to_excel(exchanges, participants, output_path=None):
    """
    Genera un Excel con una hoja por participante.
    Cada hoja tiene dos secciones: lo que debe DAR y lo que va a RECIBIR.
    """
    if output_path is None:
        output_path = Path(__file__).parent / "Intercambios.xlsx"

    names = list(participants.keys())

    # Organizar datos por participante
    data_per_person = {name: {'gives': [], 'receives': []} for name in names}

    for ex in exchanges:
        # Separar sticker ID en equipo y número
        sticker_parts = ex['sticker'].rsplit('_', 1)
        if len(sticker_parts) == 2:
            team, num = sticker_parts
        else:
            team, num = ex['sticker'], ''

        data_per_person[ex['from']]['gives'].append({
            'Para': ex['to'],
            'Equipo': team,
            'Número': num
        })
        data_per_person[ex['to']]['receives'].append({
            'De': ex['from'],
            'Equipo': team,
            'Número': num
        })

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remover hoja default

    for name in names:
        ws = wb.create_sheet(title=name)
        person = data_per_person[name]

        # Encabezado resumen
        ws.append([f"📋 Intercambios de {name}"])
        ws.append([f"Total da: {len(person['gives'])} láminas | Total recibe: {len(person['receives'])} láminas"])
        ws.append([])

        # Sección RECIBE
        ws.append(["✅ LÁMINAS QUE RECIBO"])
        ws.append(["De quién", "Equipo", "Número"])

        # Agrupar por persona
        receives_sorted = sorted(person['receives'], key=lambda x: (x['De'], x['Equipo'], x['Número']))
        for item in receives_sorted:
            ws.append([item['De'], item['Equipo'], item['Número']])

        ws.append([])
        ws.append([])

        # Sección DA
        ws.append(["📤 LÁMINAS QUE DOY"])
        ws.append(["A quién", "Equipo", "Número"])

        gives_sorted = sorted(person['gives'], key=lambda x: (x['Para'], x['Equipo'], x['Número']))
        for item in gives_sorted:
            ws.append([item['Para'], item['Equipo'], item['Número']])

        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 18
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 10

    wb.save(str(output_path))
    print(f"\n📁 Archivo Excel generado: {output_path}")


# ============================================================================
# MAIN
# ============================================================================

if __name__ == '__main__':
    print("🏆 Optimizador de Intercambio de Láminas Panini")
    print("=" * 70)
    print()

    # 1. Cargar datos
    print("📂 Cargando datos del Excel...")
    participants = load_participants()

    for name, data in participants.items():
        print(f"   {name}: {len(data['needs'])} faltantes, {len(data['swaps'])} repetidas")
    print()

    # 2. Optimizar
    exchanges, participants = optimize_exchanges(participants)

    # 3. Reporte
    print_report(exchanges, participants)

    # 4. Exportar a Excel
    export_to_excel(exchanges, participants)
