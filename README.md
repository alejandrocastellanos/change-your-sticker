# 🏆 Change Your Sticker - Panini Exchange Optimizer

Optimizes sticker exchanges between participants of a Panini World Cup album, using **Integer Linear Programming (ILP)** to maximize total trades while keeping them fair (everyone gives = receives).

## How It Works

The algorithm:
1. Reads each participant's **needs** (missing stickers) and **swaps** (duplicates) from an Excel file
2. Models the exchange as an optimization problem with fairness constraints
3. Solves it using the CBC solver (via PuLP)
4. Outputs an `Intercambios.xlsx` file with a personalized sheet per participant

## Excel Format

The input file must be named `Album Panini.xlsx` and placed in the same directory as `main.py`.

### Structure

- **Each sheet** = one participant (sheet name = participant's name)
- **Columns**:

| Column A | Column B | Column C |
|----------|----------|----------|
| Equipo / Sección | 🔴 Faltantes (I Need) | 🔵 Repetidas (Swaps) |

### Example rows

| Equipo / Sección | 🔴 Faltantes | 🔵 Repetidas |
|------------------|--------------|--------------|
| USA 🇺🇸 | 2, 5, 8, 14 | 1, 3, 7, 11, 18 |
| MEX 🇲🇽 | - | 4, 6, 10, 15 |
| ARG 🇦🇷 | 1, 3, 9 | 5, 12, 17 |

### Rules

- Use `-` or leave empty if there are no missing/duplicate stickers for a team
- Numbers should be comma-separated
- Sub-sections can use `|` separator: `🏆: 1, 4 | 🌎: 5, 7 | 📜: 17`
- The first row of each sheet must be the header row

## Setup

```bash
# Clone the repo
git clone https://github.com/alejandrocastellanos/change-your-sticker.git
cd change-your-sticker

# Create virtual environment (optional)
python3 -m venv .venv
source .venv/bin/activate

# Install dependencies
pip install -r requirements.txt
```

## Run

```bash
python3 main.py
```

### Output

1. **Terminal**: Summary of exchanges per participant and statistics
2. **Intercambios.xlsx**: Excel file with one sheet per participant containing:
   - ✅ Stickers they **receive** (from whom, team, number)
   - 📤 Stickers they **give** (to whom, team, number)

## Dependencies

- `openpyxl` - Read/write Excel files
- `PuLP` - Linear programming solver
