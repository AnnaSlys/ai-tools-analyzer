import argparse
import logging
import csv
from collections import defaultdict
from openpyxl import load_workbook


# =========================
# CONFIG
# =========================

SHEETS = {
    "Cursor": "CursorAI Waiting List",
    "Copilot365": "Copilot365 waitning list",
}

WAITING_STATUS = "license waiting list"
HIGH_PRIORITY = "high"


# =========================
# LOGGING
# =========================

def setup_logging():
    logging.basicConfig(
        filename='ai_tools.log',
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s'
    )


# =========================
# HELPERS
# =========================

def normalize(value):
    if value is None:
        return ""
    return str(value).strip().lower()


def get_headers(ws):
    return {cell.value: idx + 1 for idx, cell in enumerate(ws[1]) if cell.value}


def is_waiting(status):
    return normalize(status) == WAITING_STATUS


def is_high(priority):
    return normalize(priority) == HIGH_PRIORITY


# =========================
# PARSING
# =========================

def parse_sheet(ws, tool):
    headers = get_headers(ws)

    required_columns = [
        "Name",
        "Email",
        "Manager",
        "Status",
        "Priority (Low/Medium/High)",
        "Comments",
    ]

    missing_columns = [col for col in required_columns if col not in headers]
    if missing_columns:
        raise ValueError(
            f"Brakuje kolumn w arkuszu '{ws.title}': {missing_columns}. "
            f"Dostępne kolumny: {list(headers.keys())}"
        )

    users = []

    for row in range(2, ws.max_row + 1):
        status = ws.cell(row=row, column=headers["Status"]).value

        if not is_waiting(status):
            continue

        user = {
            "tool": tool,
            "name": ws.cell(row=row, column=headers["Name"]).value,
            "email": ws.cell(row=row, column=headers["Email"]).value,
            "email_norm": normalize(ws.cell(row=row, column=headers["Email"]).value),
            "manager": ws.cell(row=row, column=headers["Manager"]).value,
            "priority": ws.cell(row=row, column=headers["Priority (Low/Medium/High)"]).value,
            "priority_norm": normalize(ws.cell(row=row, column=headers["Priority (Low/Medium/High)"]).value),
            "comments": ws.cell(row=row, column=headers["Comments"]).value,
        }

        users.append(user)

    logging.info(f"Arkusz {ws.title}: znaleziono {len(users)} rekordów waiting")
    return users


# =========================
# ANALYSIS
# =========================

def unique_users(users):
    return len({u["email_norm"] for u in users if u["email_norm"]})


def high_priority(users):
    return len({u["email_norm"] for u in users if u["priority_norm"] == HIGH_PRIORITY})


def top_manager(users):
    counts = defaultdict(set)

    for u in users:
        if u["email_norm"]:
            manager_name = u["manager"] if u["manager"] else "Brak managera"
            counts[manager_name].add(u["email_norm"])

    if not counts:
        return "brak"

    top = max(counts.items(), key=lambda x: len(x[1]))
    return f"{top[0]} ({len(top[1])})"


def users_waiting_for_both(users):
    tools = defaultdict(set)

    for u in users:
        if u["email_norm"]:
            tools[u["email_norm"]].add(u["tool"])

    return [email for email, t in tools.items() if len(t) > 1]


def duplicate_users_within_tool(users):
    seen = set()
    duplicates = []

    for u in users:
        if not u["email_norm"]:
            continue

        key = (u["tool"], u["email_norm"])
        if key in seen:
            duplicates.append(u)
        else:
            seen.add(key)

    return duplicates


# =========================
# OUTPUT
# =========================

def build_teams_message(results, all_users):
    lines = []
    lines.append("AI tools waiting list - summary")
    lines.append("")

    for r in results:
        lines.append(
            f"{r['tool']}: {r['unique']} waiting "
            f"(High: {r['high']}, top manager: {r['manager']})"
        )

    total = unique_users(all_users)
    both = len(users_waiting_for_both(all_users))

    lines.append("")
    lines.append(f"Total unique users waiting: {total}")
    lines.append(f"Users waiting for both tools: {both}")

    return "\n".join(lines)


def save_waiting_users_csv(users):
    with open("waiting_users.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Tool", "Name", "Email", "Manager", "Priority", "Comments"])

        for u in users:
            writer.writerow([
                u["tool"],
                u["name"],
                u["email"],
                u["manager"],
                u["priority"],
                u["comments"]
            ])


def save_summary_csv(results):
    with open("ai_tools_summary.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Tool", "Unique waiting users", "High priority", "Top manager"])

        for r in results:
            writer.writerow([
                r["tool"],
                r["unique"],
                r["high"],
                r["manager"]
            ])


def save_both_tools_csv(users):
    emails_waiting_for_both = set(users_waiting_for_both(users))

    with open("waiting_for_both_tools.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Tool", "Name", "Email", "Manager", "Priority"])

        for u in users:
            if u["email_norm"] in emails_waiting_for_both:
                writer.writerow([
                    u["tool"],
                    u["name"],
                    u["email"],
                    u["manager"],
                    u["priority"]
                ])


def save_duplicates_csv(users):
    duplicates = duplicate_users_within_tool(users)

    with open("duplicates_within_tool.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Tool", "Name", "Email", "Manager", "Priority"])

        for u in duplicates:
            writer.writerow([
                u["tool"],
                u["name"],
                u["email"],
                u["manager"],
                u["priority"]
            ])


def save_manager_summary_csv(tool_name, users):
    manager_counts = defaultdict(set)

    for u in users:
        if u["email_norm"]:
            manager_name = u["manager"] if u["manager"] else "Brak managera"
            manager_counts[manager_name].add(u["email_norm"])

    filename = f"{tool_name.lower()}_manager_summary.csv"

    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Manager", "Waiting users"])

        for manager, emails in sorted(manager_counts.items(), key=lambda x: len(x[1]), reverse=True):
            writer.writerow([manager, len(emails)])


def save_priority_summary_csv(tool_name, users):
    priority_counts = defaultdict(set)

    for u in users:
        if u["email_norm"]:
            priority_name = u["priority"] if u["priority"] else "Brak priorytetu"
            priority_counts[priority_name].add(u["email_norm"])

    filename = f"{tool_name.lower()}_priority_summary.csv"

    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Priority", "Waiting users"])

        for priority, emails in sorted(priority_counts.items(), key=lambda x: len(x[1]), reverse=True):
            writer.writerow([priority, len(emails)])


# =========================
# MAIN
# =========================

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("file", nargs="?", default="AI Tools.xlsx")
    args = parser.parse_args()

    setup_logging()
    logging.info(f"Start analizy pliku: {args.file}")

    wb = load_workbook(args.file)

    all_users = []
    results = []

    print("Dostępne arkusze:", wb.sheetnames)

    for tool, sheet in SHEETS.items():
        if sheet not in wb.sheetnames:
            print(f"Brak arkusza: {sheet}")
            print(f"Dostępne arkusze: {wb.sheetnames}")
            logging.warning(f"Brak arkusza: {sheet}")
            continue

        ws = wb[sheet]
        users = parse_sheet(ws, tool)
        all_users.extend(users)

        result = {
            "tool": tool,
            "unique": unique_users(users),
            "high": high_priority(users),
            "manager": top_manager(users)
        }

        results.append(result)

        print(f"\n=== {tool} ===")
        print(f"Users: {result['unique']}")
        print(f"High: {result['high']}")
        print(f"Top manager: {result['manager']}")

        save_manager_summary_csv(tool, users)
        save_priority_summary_csv(tool, users)

    message = build_teams_message(results, all_users)

    print("\n=== TEAMS MESSAGE ===")
    print(message)

    save_waiting_users_csv(all_users)
    save_summary_csv(results)
    save_both_tools_csv(all_users)
    save_duplicates_csv(all_users)

    with open("teams_message.txt", "w", encoding="utf-8") as f:
        f.write(message)

    print("\nWygenerowane pliki:")
    print("- waiting_users.csv")
    print("- ai_tools_summary.csv")
    print("- waiting_for_both_tools.csv")
    print("- duplicates_within_tool.csv")
    print("- cursor_manager_summary.csv")
    print("- cursor_priority_summary.csv")
    print("- copilot365_manager_summary.csv")
    print("- copilot365_priority_summary.csv")
    print("- teams_message.txt")
    print("- ai_tools.log")


if __name__ == "__main__":
    main()