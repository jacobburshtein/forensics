import os
import sqlite3
import pandas as pd
import sys

# =============================
# Output paths (Desktop)
# =============================
DESKTOP_DIR = os.path.join(os.path.expanduser("~"), "Desktop")


def get_excel_path_for_user(user_path: str) -> str:
    base = os.path.basename(os.path.normpath(user_path))
    if not base:
        base = "user"
    filename = f"browser_artifacts_{base}.xlsx"
    return os.path.join(DESKTOP_DIR, filename)


# =============================
# Get user paths
# =============================
def parse_input_paths(raw: str):
    # תומך בפסיקים/נקודה-פסיק/שורה חדשה
    parts = [p.strip().strip('"').strip("'") for p in raw.replace(";", "\n").replace(",", "\n").splitlines()]
    return [p for p in parts if p]


def get_user_paths():
    if len(sys.argv) > 1:
        # אפשר להעביר כמה נתיבים: python script.py "C:\Users\a" "C:\Users\b"
        return [p.strip().strip('"').strip("'") for p in sys.argv[1:] if p.strip()]

    raw = input(
        'הכנס נתיב/ים לתיקיית משתמש ב-Windows (אפשר כמה, מופרדים בפסיק/נקודה-פסיק)\n'
        'דוגמה: C:\\Users\\pc  או  C:\\Users\\pc; C:\\Users\\User2\n'
        '> '
    ).strip()
    return parse_input_paths(raw)

def expand_to_user_dirs(path: str):
    """
    מקבל:
    - כונן (C:\\)
    - או Windows
    - או Users
    ומחזיר רשימת תיקיות משתמשים אמיתיים
    """
    users_dir = path

    # אם נתנו כונן → ניכנס ל-Users
    if os.path.isdir(os.path.join(path, "Users")):
        users_dir = os.path.join(path, "Users")

    # אם נתנו Windows → נעלה תיקייה וניכנס ל-Users
    if os.path.basename(path).lower() == "windows":
        root = os.path.dirname(path)
        users_dir = os.path.join(root, "Users")

    if not os.path.isdir(users_dir):
        return []

    skip = {"public", "default", "default user", "all users"}

    user_dirs = []
    for name in os.listdir(users_dir):
        full = os.path.join(users_dir, name)
        if (
            os.path.isdir(full)
            and name.lower() not in skip
        ):
            user_dirs.append(full)

    return user_dirs

# =============================
# Browser paths from user path
# =============================
def get_browser_paths(user_path):
    """
    מקבל נתיב בסיס של משתמש (למשל: C:\\Users\\pc)
    ומנסה למצוא בו אוטומטית את קבצי History ו-Web Data
    של דפדפנים נפוצים (Chrome / Edge).
    ניתן גם להעביר ישירות נתיב לתיקיית הפרופיל (User Data\\Default).
    """
    if not os.path.exists(user_path):
        return {}

    profiles = {}

    # מקרה 1: הנתיב שכבר הועבר הוא תיקיית פרופיל (מכיל History / Web Data)
    direct_history = os.path.join(user_path, "History")
    direct_webdata = os.path.join(user_path, "Web Data")
    if os.path.exists(direct_history) or os.path.exists(direct_webdata):
        profiles["profile"] = {
            "history": direct_history,
            "webdata": direct_webdata,
        }
        return profiles

    # מקרה 2: הנתיב הוא תיקיית המשתמש (C:\Users\<user>)
    base_local = os.path.join(user_path, "AppData", "Local")

    candidates = {
        "chrome_default": {
            "history": os.path.join(base_local, r"Google\Chrome\User Data\Default\History"),
            "webdata": os.path.join(base_local, r"Google\Chrome\User Data\Default\Web Data"),
        },
        "edge_default": {
            "history": os.path.join(base_local, r"Microsoft\Edge\User Data\Default\History"),
            "webdata": os.path.join(base_local, r"Microsoft\Edge\User Data\Default\Web Data"),
        },
    }

    for name, p in candidates.items():
        if os.path.exists(p["history"]) or os.path.exists(p["webdata"]):
            profiles[name] = p

    return profiles

# =============================
# Open SQLite file directly (read-only)
# =============================
def open_sqlite_file(file_path):
    if not os.path.exists(file_path):
        return None
    
    try:
        # Open in read-only mode to avoid locking issues
        uri = f"file:{file_path}?mode=ro"
        return sqlite3.connect(uri, uri=True)
    except Exception as e:
        print(f"[!] שגיאה בפתיחת הקובץ {file_path}: {e}")
        return None

# =============================
# Extractors
# =============================
def extract_table(conn, query):
    try:
        return pd.read_sql_query(query, conn)
    except:
        return pd.DataFrame()

def extract_history(conn):
    urls = extract_table(conn, """
        SELECT url, title, visit_count,
               datetime(last_visit_time/1000000-11644473600,'unixepoch') AS last_visit
        FROM urls
        ORDER BY visit_count DESC
    """)

    downloads = extract_table(conn, """
        SELECT target_path, tab_url,
               datetime(start_time/1000000-11644473600,'unixepoch') AS start_time
        FROM downloads
    """)

    search = extract_table(conn, """
        SELECT term
        FROM keyword_search_terms
    """)

    return urls, downloads, search

def extract_webdata(conn):
    autofill = extract_table(conn, """
        SELECT name, value,
               datetime(date_last_used,'unixepoch') AS last_used
        FROM autofill
    """)

    credit_cards = extract_table(conn, """
        SELECT
            guid,
            name_on_card,
            card_number_encrypted,
            expiration_month,
            expiration_year,
            datetime(date_modified, 'unixepoch') AS date_modified,
            datetime(use_date, 'unixepoch') AS use_date
        FROM credit_cards
    """)

    return autofill, credit_cards

# =============================
# Print data to terminal
# =============================
def print_dataframe(df, title):
    print("\n" + "="*80)
    print(f"  {title}")
    print("="*80)
    if df.empty:
        print("  אין נתונים")
    else:
        print(df.to_string(index=False))
    print("="*80)

# =============================
# Main process
# =============================
def run(case_dirs):
    for case_dir in case_dirs:
        process_case(case_dir)


def process_case(case_dir):
    raw_paths = [case_dir]
    user_paths = []

    for p in raw_paths:
        expanded = expand_to_user_dirs(p)
        if expanded:
            user_paths.extend(expanded)
        else:
            user_paths.append(p)

    if not user_paths:
        print("[!] לא הוזנו נתיבים")
        return

    for user_path in user_paths:
        print("\n" + "#" * 80)
        print(f"# נתיב קלט: {user_path}")
        print("#" * 80)

        if not os.path.exists(user_path):
            print(f"[!] שגיאה: הנתיב לא קיים: {user_path}")
            continue

        print(f"\n[+] מחפש קבצים תחת נתיב המשתמש: {user_path}\n")

        profiles = get_browser_paths(user_path)
        if not profiles:
            print("[!] לא נמצאו קבצי History או Web Data בנתיב שצוין")
            continue

        excel_path = get_excel_path_for_user(user_path)
        print(f"[+] מייצא נתונים לקובץ Excel: {excel_path}")

        # מצטברים לכל הדפדפנים יחד (Chrome + Edge)
        all_urls = []
        all_downloads = []
        all_search = []
        all_autofill = []
        all_credit_cards = []

        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            for profile_name, paths in profiles.items():
                print(f"\n=== פרופיל: {profile_name} ===")

                # ---- History ----
                if os.path.exists(paths["history"]):
                    print("\n[+] מחלץ נתוני History...")
                    conn = open_sqlite_file(paths["history"])
                    if conn:
                        urls, downloads, search = extract_history(conn)

                        # מוסיפים עמודת מקור (דפדפן/פרופיל) לצורך איחוד
                        urls["profile"] = profile_name
                        downloads["profile"] = profile_name
                        search["profile"] = profile_name

                        # Accumulate for merged sheets בלבד
                        all_urls.append(urls)
                        all_downloads.append(downloads)
                        all_search.append(search)

                        # Also print to terminal
                        print_dataframe(urls, "URLs - היסטוריית גלישה")
                        print_dataframe(downloads, "Downloads - הורדות")
                        print_dataframe(search, "Search Terms - מונחי חיפוש")

                        conn.close()
                else:
                    print("[!] קובץ History לא נמצא")

                # ---- Web Data ----
                if os.path.exists(paths["webdata"]):
                    print("\n[+] מחלץ נתוני Web Data...")
                    conn = open_sqlite_file(paths["webdata"])
                    if conn:
                        autofill, credit_cards = extract_webdata(conn)

                        # מוסיפים עמודת מקור (דפדפן/פרופיל)
                        autofill["profile"] = profile_name
                        credit_cards["profile"] = profile_name

                        # Accumulate for merged sheets בלבד
                        all_autofill.append(autofill)
                        all_credit_cards.append(credit_cards)

                        # Also print to terminal
                        print_dataframe(autofill, "Autofill - מילוי אוטומטי")
                        print_dataframe(credit_cards, "Credit Cards - כרטיסי אשראי")

                        conn.close()
                else:
                    print("[!] קובץ Web Data לא נמצא")

            # יצירת גיליונות מאוחדים (Chrome + Edge יחד)
            if all_urls:
                pd.concat(all_urls, ignore_index=True).to_excel(
                    writer, sheet_name="all_urls", index=False
                )
            if all_downloads:
                pd.concat(all_downloads, ignore_index=True).to_excel(
                    writer, sheet_name="all_downloads", index=False
                )
            if all_search:
                pd.concat(all_search, ignore_index=True).to_excel(
                    writer, sheet_name="all_search_terms", index=False
                )
            if all_autofill:
                pd.concat(all_autofill, ignore_index=True).to_excel(
                    writer, sheet_name="all_autofill", index=False
                )
            if all_credit_cards:
                pd.concat(all_credit_cards, ignore_index=True).to_excel(
                    writer, sheet_name="all_credit_cards", index=False
                )
    
    print("\n[+] סיום חילוץ נתונים\n")

def main():
    case_dirs = get_user_paths()
    run(case_dirs)
if __name__ == "__main__":
    main()
