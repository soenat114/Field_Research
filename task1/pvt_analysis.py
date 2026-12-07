"""Run: python pvt_analysis.py task1.xlsx (or a 10-column PsyToolkit .txt export).
Excel files require openpyxl. Redirect output to a CSV file to save the table.
"""
import csv
import sys
from pathlib import Path
from statistics import mean, quantiles

def read_trials(path):
    if path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        sheet = load_workbook(path, read_only=True, data_only=True).active
        rows = sheet.iter_rows(min_row=2, values_only=True)
    else:
        rows = (line.split() for line in path.read_text(encoding="utf-8-sig").splitlines()
                if line.strip())
    return [(int(row[1]), float(row[5])) for row in rows if row[0] is not None]

def summarize(trials):
    early = sum(code in (0, 2) or (code == 1 and rt < 100) for code, rt in trials)
    pre = sum(code == 2 for code, rt in trials)
    lapses = sum(code == 3 or (code == 1 and rt >= 500) for code, rt in trials)
    valid = [rt for code, rt in trials if code == 1 and 100 <= rt < 500]
    assert len(valid) + early + lapses == len(trials)
    # Responses with a recorded post-stimulus RT, including measured lapses.
    speeds = sorted(1000 / rt for code, rt in trials if code in (1, 3) and rt >= 100)
    deciles = quantiles(speeds, n=10, method="inclusive")
    k = max(1, int(len(speeds) * 0.1 + 0.5))
    return [
        ("Total trials", len(trials), "trials"), ("Valid trials", len(valid), "trials"),
        ("Error trials", early + lapses, "trials"), ("False starts / anticipations", early, "trials"),
        ("Lapse trials", lapses, "trials"), ("1/RT", mean(speeds), "1/s"),
        ("1/RT500", mean(1000 / rt for rt in valid), "1/s"),
        ("1/RT variability", deciles[-1] - deciles[0], "1/s"),
        ("False RT", 100 * pre / (len(trials) - pre), "%"),
        ("Lapses", lapses, "trials"), ("Fastest 10%", mean(speeds[-k:]), "1/s"),
        ("Slowest 10%", mean(speeds[:k]), "1/s")]

if __name__ == "__main__":
    writer = csv.writer(sys.stdout)
    writer.writerow(["Measure", "Result", "Unit"])
    for name, value, unit in summarize(read_trials(Path(sys.argv[1]))):
        writer.writerow([name, round(value, 4), unit])
