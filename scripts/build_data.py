"""Purpose: Validate the Tiger OB workbook and produce public website data.
Input: data/虎霸攻守紀錄表_V5_修正版.xlsx.
Output: site/data.json; exits nonzero if a required record is inconsistent.
Dependencies: openpyxl.
Example: python scripts/build_data.py
"""

import json
import sys
from collections import Counter
from datetime import datetime, time, timedelta, timezone
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "data" / "虎霸攻守紀錄表_V5_修正版.xlsx"
OUTPUT = ROOT / "site" / "data.json"
SHEETS = {"總戰績表", "名單總表", "All_Batting", "All_Pitching", "All_Fielding"}


def fail(message):
    raise ValueError(message)


def number(value, label):
    if value is None or value == "":
        return 0
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        fail(f"{label}: expected a number, got {value!r}")
    if value < 0 or int(value) != value:
        fail(f"{label}: expected a nonnegative integer, got {value!r}")
    return int(value)


def optional_number(value, label):
    if value is None or value == "":
        return None
    return number(value, label)


def iso_date(value, label):
    if not isinstance(value, datetime):
        fail(f"{label}: expected an Excel date, got {value!r}")
    return value.date().isoformat()


def jersey(value, label):
    if value is None or value == "":
        fail(f"{label}: missing jersey number")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def player_key(number_value, name_value, label):
    name = str(name_value or "").strip()
    if not name:
        fail(f"{label}: missing player name")
    return f"{jersey(number_value, label)}|{name}"


def matchup(text, label):
    parts = [part.strip() for part in str(text or "").split("vs")]
    if len(parts) != 2 or parts.count("虎霸") != 1 or not all(parts):
        fail(f"{label}: expected one '虎霸' in a two-team matchup, got {text!r}")
    return parts, 0 if parts[0] == "虎霸" else 1


def score_pair(value, label):
    # Existing score cells are formatted by Excel as time. The first side is
    # the hour and the second side is the minute; this is validated as runs.
    if isinstance(value, (datetime, time)):
        return value.hour, value.minute
    if isinstance(value, str):
        parts = value.strip().split(":")
        if len(parts) == 2 and all(part.isdigit() for part in parts):
            return int(parts[0]), int(parts[1])
    fail(f"{label}: score must be HH:MM or two numeric run columns")


def innings_to_outs(value, label):
    if value is None or value == "":
        return 0
    if not isinstance(value, (int, float)) or value < 0:
        fail(f"{label}: invalid pitching innings {value!r}")
    whole = int(value)
    fraction = round(value - whole, 2)
    if fraction not in (0, 0.1, 0.2, 0.33, 0.67):
        fail(f"{label}: innings fraction must be .00, .1, .2, .33 or .67")
    return whole * 3 + {0: 0, 0.1: 1, 0.2: 2, 0.33: 1, 0.67: 2}[fraction]


def check_headers(sheet, expected):
    for column, label in expected.items():
        actual = str(sheet[f"{column}1"].value or "").replace("\n", "").strip()
        if label not in actual:
            fail(f"{sheet.title}!{column}1: expected {label!r}, got {actual!r}")


def make_record(sheet, row, players, games):
    key = player_key(sheet.cell(row, 1).value, sheet.cell(row, 2).value, f"{sheet.title}!A{row}:B{row}")
    if key not in players:
        fail(f"{sheet.title}!{row}: player {key} is missing from 名單總表")
    date = iso_date(sheet.cell(row, 3).value, f"{sheet.title}!C{row}")
    matchup_value = str(sheet.cell(row, 4).value or "").strip()
    if "vs" in matchup_value:
        teams, tiger_side = matchup(matchup_value, f"{sheet.title}!D{row}")
        opponent = teams[1 - tiger_side]
    else:
        opponent = matchup_value
    game_key = f"{date}|{opponent}"
    if game_key not in games:
        fail(f"{sheet.title}!{row}: game {game_key} is missing from 總戰績表")
    return {"player_id": players[key]["id"], "game_id": games[game_key]["id"]}


def build():
    if not SOURCE.exists():
        fail(f"Missing source file: {SOURCE}")
    # V5 uses formulas for the roster and derived counts. Read Excel's saved
    # calculation results rather than treating the formula text as player data.
    wb = load_workbook(SOURCE, data_only=True, read_only=False)
    if not SHEETS.issubset(set(wb.sheetnames)):
        fail(f"Missing required sheets: {sorted(SHEETS - set(wb.sheetnames))}")
    check_headers(wb["總戰績表"], {"A": "賽事名稱", "B": "對戰日期", "C": "對戰組合", "D": "比數", "E": "勝敗"})
    check_headers(wb["名單總表"], {"A": "背號", "B": "姓名"})
    for name in ("All_Batting", "All_Pitching", "All_Fielding"):
        check_headers(wb[name], {"A": "#", "B": "Name", "C": "對戰日期", "D": "對戰組合"})

    roster = {}
    for row in range(2, wb["名單總表"].max_row + 1):
        ws = wb["名單總表"]
        if ws.cell(row, 1).value in (None, "") and ws.cell(row, 2).value in (None, ""):
            continue
        key = player_key(ws.cell(row, 1).value, ws.cell(row, 2).value, f"名單總表!{row}")
        if key in roster:
            fail(f"名單總表!{row}: duplicate player {key}")
        number_text, name = key.split("|", 1)
        roster[key] = {"id": key, "jersey": number_text, "name": name}

    players = list(roster.values())
    duplicate_names = [name for name, count in Counter(person["name"] for person in players).items() if count > 1]
    if duplicate_names:
        fail(f"名單總表: same name under multiple jerseys: {', '.join(duplicate_names)}; verify the jersey numbers or add a stable player ID")

    games = {}
    for row in range(2, wb["總戰績表"].max_row + 1):
        ws = wb["總戰績表"]
        if ws.cell(row, 2).value is None:
            continue
        date = iso_date(ws.cell(row, 2).value, f"總戰績表!B{row}")
        teams, tiger_side = matchup(ws.cell(row, 3).value, f"總戰績表!C{row}")
        opponent = teams[1 - tiger_side]
        key = f"{date}|{opponent}"
        if key in games:
            fail(f"總戰績表!{row}: duplicate game {key}; add a game number to distinguish it")
        score = ws.cell(row, 4).value
        declared = str(ws.cell(row, 5).value or "").strip().upper()
        game = {"id": key, "date": date, "season": date[:4], "event": str(ws.cell(row, 1).value or "").strip(),
                "matchup": " vs ".join(teams), "opponent": opponent, "venue": str(ws.cell(row, 6).value or "").strip(),
                "status": "scheduled", "team_runs": None, "opponent_runs": None, "result": None}
        if score is not None:
            left, right = score_pair(score, f"總戰績表!D{row}")
            tiger_runs, opponent_runs = ((left, right) if tiger_side == 0 else (right, left))
            result = "W" if tiger_runs > opponent_runs else "L" if tiger_runs < opponent_runs else "T"
            if declared != result:
                fail(f"總戰績表!{row}: score says {result}, but 勝敗 says {declared!r}")
            game.update(status="completed", team_runs=tiger_runs, opponent_runs=opponent_runs, result=result)
        elif declared:
            fail(f"總戰績表!{row}: result exists without a score")
        games[key] = game

    collections = {"batting": [], "pitching": [], "fielding": []}
    seen = {name: set() for name in collections}
    specs = {
        "batting": ("All_Batting", {"started": 5, "games": 6, "pa": 7, "ab": 8, "runs": 9,
                                    "singles": 12, "doubles": 13, "triples": 14, "hr": 15, "rbi": 16,
                                    "bb": 18, "so": 21, "hbp": 22, "sb": 23, "cs": 24, "sf": 26}),
        "pitching": ("All_Pitching", {"started": 5, "games": 6, "wins": 7, "losses": 8,
                                      "saves": 9, "batters_faced": 11, "pitches": 14, "runs": 16,
                                      "earned_runs": 18, "so": 21, "hits": 24, "bb": 25, "hbp": 31}),
        "fielding": ("All_Fielding", {"games": 5, "throw_errors": 6, "fly_errors": 7,
                                      "po": 9, "assists": 10, "sba": 11, "cs": 12,
                                      "dp": 13, "tp": 14, "pb": 15, "pickoff_failed": 16, "pickoffs": 17}),
    }
    for kind, (sheet_name, mapping) in specs.items():
        ws = wb[sheet_name]
        for row in range(3, ws.max_row + 1):
            if ws.cell(row, 1).value in (None, "") and ws.cell(row, 2).value in (None, ""):
                continue
            record = make_record(ws, row, roster, games)
            pair = (record["player_id"], record["game_id"])
            if pair in seen[kind]:
                fail(f"{sheet_name}!{row}: duplicate player/game record")
            seen[kind].add(pair)
            for field, column in mapping.items():
                record[field] = number(ws.cell(row, column).value, f"{sheet_name}!{get_column_letter(column)}{row}")
            if kind == "batting":
                record["hits"] = sum(record[field] for field in ("singles", "doubles", "triples", "hr"))
                if record["ab"] > record["pa"] or record["hits"] > record["ab"]:
                    fail(f"{sheet_name}!{row}: batting totals exceed their denominator")
            if kind == "pitching":
                record["outs"] = innings_to_outs(ws.cell(row, 10).value, f"{sheet_name}!J{row}")
                record["hr"] = optional_number(ws.cell(row, 34).value, f"{sheet_name}!AH{row}")
            if kind == "fielding":
                record["errors"] = record["throw_errors"] + record["fly_errors"]
                record["chances"] = record["po"] + record["assists"] + record["errors"]
            collections[kind].append(record)

    result = {"team": "虎霸", "source": SOURCE.name,
              "last_updated": datetime.now(timezone(timedelta(hours=8))).date().isoformat(),
              "players": players,
              "games": list(games.values()), **collections}
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    counts = {kind: len(collections[kind]) for kind in collections}
    print(json.dumps({"players": len(players), "games": len(games), **counts}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        build()
    except ValueError as exc:
        print(f"Data validation failed: {exc}", file=sys.stderr)
        sys.exit(1)
