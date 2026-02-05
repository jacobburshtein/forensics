import os
import pandas as pd
import sys
import xml.etree.ElementTree as ET

from typing import Dict, List
from Registry import Registry  # type: ignore
import struct
from datetime import datetime



# =============================
# Desktop output helpers
# =============================
DESKTOP_DIR = os.path.join(os.path.expanduser("~"), "Desktop")


def get_output_dir_for_case(case_dir: str) -> str:
    return DESKTOP_DIR


def get_excel_path(case_dir: str) -> str:
    base = os.path.basename(os.path.normpath(case_dir)) or "Windows"
    return os.path.join(
        DESKTOP_DIR,
        f"device_connections_{base}.xlsx"
    )


# =============================
# SYSTEMTIME to datetime
# =============================
def systemtime_to_datetime(raw):
    """
    מקבל ערך SYSTEMTIME (bytes או list[int])
    מחזיר datetime או None
    """
    if raw is None:
        return None

    try:
        if isinstance(raw, (bytes, bytearray)):
            y, m, _, d, hh, mm, ss, ms = struct.unpack("<8H", raw)
        elif isinstance(raw, (list, tuple)):
            y, m, _, d, hh, mm, ss, ms = raw
        else:
            return None

        return datetime(y, m, d, hh, mm, ss, ms * 1000)
    except Exception:
        return None
        
# =============================
# Get input paths from user
# =============================
def get_case_dirs() -> list[str]:
    """
    מקבל נתיב אחד או יותר (מופרדים בפסיק)
    ומחזיר רשימת נתיבים
    """
    if len(sys.argv) > 1:
        return [p.strip().strip('"').strip("'") for p in sys.argv[1:]]

    raw = input(
        "הכנס נתיב אחד או יותר (מופרדים בפסיק)\n"
        "דוגמה:\n"
        "C:\\Mount\\Windows, C:\\Images\\WIN10\\Windows\n"
        "> "
    )

    return [
        p.strip().strip('"').strip("'")
        for p in raw.split(",")
        if p.strip()
    ]



def get_system_hive_path(case_dir: str) -> str:
    """
    מקבל נתיב לתיקייה הראשית של המחשב / העתק,
    ומחזיר את הנתיב ל-SYSTEM hive.
    תרחישים נתמכים:
    - case_dir הוא כבר תיקיית Windows
    - case_dir מכיל בתוכו תיקיית Windows (למשל C:\\Mount\\Windows)
    - case_dir הוא תיקייה שמכילה ישירות SYSTEM
    - case_dir הוא System32\\config
    """
    # מקרה 1: המשתמש נתן ישירות תיקייה שמכילה SYSTEM
    direct = os.path.join(case_dir, "SYSTEM")
    if os.path.exists(direct):
        return direct

    try:
        for name in os.listdir(case_dir):
            if name.upper() == "SYSTEM":
                return os.path.join(case_dir, name)
    except Exception:
        pass

    # ננסה קודם למצוא תיקיית Windows בתוך case_dir
    windows_dir = case_dir
    try:
        for name in os.listdir(case_dir):
            if name.lower() == "windows":
                windows_dir = os.path.join(case_dir, name)
                break
    except Exception:
        pass

    # מקרה: case_dir הוא כבר תיקיית Windows, או שמצאנו Windows בתוכו
    config_path = os.path.join(windows_dir, "System32", "config", "SYSTEM")
    return config_path


# =============================
# Helpers for offline SYSTEM / SOFTWARE hives
# =============================
def _reg_get_value(key, value_name: str):
    try:
        return key.value(value_name).value()
    except Exception:
        return None


def _reg_list_subkeys_safe(key):
    try:
        return key.subkeys()
    except Exception:
        return []


def _detect_current_control_set(reg: "Registry.Registry") -> str:
    # HKLM\SYSTEM\Select -> Current (DWORD) => ControlSet00X
    try:
        select = reg.open("Select")
        current = _reg_get_value(select, "Current")
        if isinstance(current, int) and current > 0:
            return f"ControlSet{current:03d}"
    except Exception:
        pass
    return "ControlSet001"


def get_software_hive_path(case_dir: str) -> str:
    """
    מקבל נתיב לתיקייה הראשית של המחשב / העתק,
    ומחזיר את הנתיב ל-SOFTWARE hive.
    תרחישים נתמכים:
    - case_dir הוא כבר תיקייה שמכילה SOFTWARE
    - case_dir מכיל תיקיית Windows -> <Windows>\System32\config\SOFTWARE
    """
    # מקרה 1: תיקייה שמכילה SOFTWARE ישירות
    direct = os.path.join(case_dir, "SOFTWARE")
    if os.path.exists(direct):
        return direct

    try:
        for name in os.listdir(case_dir):
            if name.upper() == "SOFTWARE":
                return os.path.join(case_dir, name)
    except Exception:
        pass

    # ננסה למצוא תיקיית Windows בתוך case_dir
    windows_dir = case_dir
    try:
        for name in os.listdir(case_dir):
            if name.lower() == "windows":
                windows_dir = os.path.join(case_dir, name)
                break
    except Exception:
        pass

    return os.path.join(windows_dir, "System32", "config", "SOFTWARE")


def _parse_usb_vendor_product(dev_type_name: str, hardware_id) -> (str, str):
    """
    מנסה לחלץ Vendor / Product משם המכשיר או מה-HardwareID.
    מחזיר (vendor, product) כמחרוזות (ייתכנו ריקות אם לא נמצא).
    """
    import re

    text_parts = [dev_type_name or ""]
    if isinstance(hardware_id, list):
        text_parts.extend([str(x) for x in hardware_id])
    elif isinstance(hardware_id, str):
        text_parts.append(hardware_id)

    txt = " ".join(text_parts)

    vendor = ""
    product = ""

    # ניסיון ראשון: Ven_XXX / Prod_YYY (USBSTOR)
    m_ven = re.search(r"[Vv]en_([^&\\]+)", txt)
    m_prod = re.search(r"[Pp]rod_([^&\\]+)", txt)
    if m_ven:
        vendor = m_ven.group(1)
    if m_prod:
        product = m_prod.group(1)

    # ניסיון שני: VID_XXXX / PID_XXXX (USB)
    if not vendor:
        m_vid = re.search(r"VID_([0-9A-Fa-f]{4})", txt)
        if m_vid:
            vendor = m_vid.group(1)
    if not product:
        m_pid = re.search(r"PID_([0-9A-Fa-f]{4})", txt)
        if m_pid:
            product = m_pid.group(1)

    return vendor, product


def extract_usb_bluetooth_from_system_hive(system_hive_path: str):
    """
    קורא קובץ SYSTEM מנותק ומחלץ ממנו:
    - USB devices (USBSTOR / USB)
    - Bluetooth devices (BTHPORT / BTHENUM)
    מחזיר שני DataFrame: usb_df, bt_df
    """
    if Registry is None:
        print("[!] חסרה ספרייה לקריאת SYSTEM hive. התקן: pip install python-registry")
        return pd.DataFrame(), pd.DataFrame()

    if not os.path.exists(system_hive_path):
        print(f"[!] SYSTEM hive לא נמצא: {system_hive_path}")
        return pd.DataFrame(), pd.DataFrame()

    try:
        reg = Registry.Registry(system_hive_path)
    except Exception as e:
        print(f"[!] שגיאה בפתיחת SYSTEM hive: {e}")
        return pd.DataFrame(), pd.DataFrame()

    control_set = _detect_current_control_set(reg)

    usb_rows: List[Dict] = []
    bt_rows: List[Dict] = []

    # ---- USB: Enum\USBSTOR + Enum\USB ----
    usb_paths = [
        fr"{control_set}\Enum\USBSTOR",
        fr"{control_set}\Enum\USB",
    ]

    for base_path in usb_paths:
        try:
            base = reg.open(base_path)
        except Exception:
            continue

        for dev_type in _reg_list_subkeys_safe(base):
            for inst in _reg_list_subkeys_safe(dev_type):
                hwid = _reg_get_value(inst, "HardwareID")
                vendor, product = _parse_usb_vendor_product(dev_type.name(), hwid)

                row = {
                    "device_type": dev_type.name().split("&")[0],  # Disk / CDRom / Volume
                    "instance_id": inst.name(),
                    "last_write": getattr(inst, "timestamp", lambda: None)(),
                    "vendor": vendor,
                    "product": product,
                    "friendly_name": _reg_get_value(inst, "FriendlyName"),
                    "container_id": _reg_get_value(inst, "ContainerID"),
                }
                usb_rows.append(row)

    # ---- Bluetooth: Services\BTHPORT\Parameters\Devices + Enum\BTHENUM----
    bt_paths = [
        fr"{control_set}\Services\BTHPORT\Parameters\Devices",
        fr"{control_set}\Enum\BTHENUM",
    ]

    for base_path in bt_paths:
        try:
            base = reg.open(base_path)
        except Exception:
            continue

        for dev in _reg_list_subkeys_safe(base):
            children = _reg_list_subkeys_safe(dev) or [dev]

            for node in children:
                # מזהה את ה-device_type כמו שעשינו ב-USB (למשל: "Headset", "Keyboard")
                device_type = dev.name().split("&")[0]

                row = {
                    "vendor": _reg_get_value(node, "Mfg"),
                    "device_type": device_type,                # סוג המכשיר
                    "instance_id": "" if node is dev else node.name(),  # מזהה מופע
                    "last_write": getattr(node, "timestamp", lambda: None)(),
                    "name": _reg_get_value(node, "Name"),      # שם מערכת
                    "friendly_name": _reg_get_value(node, "FriendlyName"), # שם ידידותי למשתמש
                    "hardware_id": _reg_get_value(node, "HardwareID"),    # מזהה חומרה
                }
                bt_rows.append(row)


    usb_df = pd.DataFrame(usb_rows)
    bt_df = pd.DataFrame(bt_rows)

    return usb_df, bt_df


def extract_wifi_from_software_hive(software_hive_path: str) -> pd.DataFrame:
    """
    קורא קובץ SOFTWARE מנותק ומחלץ ממנו פרופילי WiFi (SSID) מתוך:
    SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\NetworkList\\Profiles
    """
    if not os.path.exists(software_hive_path):
        print(f"[!] SOFTWARE hive לא נמצא: {software_hive_path}")
        return pd.DataFrame()

    try:
        reg = Registry.Registry(software_hive_path)
    except Exception as e:
        print(f"[!] שגיאה בפתיחת SOFTWARE hive: {e}")
        return pd.DataFrame()

    wifi_rows: List[Dict] = []

    base_path = r"Microsoft\Windows NT\CurrentVersion\NetworkList\Profiles"
    try:
        base = reg.open(base_path)
    except Exception:
        # אין מפתח כזה – נחזיר ריק
        return pd.DataFrame()


    for profile_key in _reg_list_subkeys_safe(base):
        raw_created = _reg_get_value(profile_key, "DateCreated")
        raw_last = _reg_get_value(profile_key, "DateLastConnected")

        guid = profile_key.name()

        row = {
            "profile_guid": guid,
            "ssid": _reg_get_value(profile_key, "ProfileName"),

            "date_created": systemtime_to_datetime(raw_created),
            "date_last_connected": systemtime_to_datetime(raw_last),

        }
        wifi_rows.append(row)

    return pd.DataFrame(wifi_rows)


def extract_wifi_passwords_from_interfaces(case_dir: str) -> pd.DataFrame:
    """
    מחלץ פרופילי WiFi וסיסמאות (keyMaterial) מקבצי ה-XML של Wlansvc:
    <root>\ProgramData\Microsoft\Wlansvc\Profiles\Interfaces\<IF_GUID>\*.xml

    הערה: ברוב המקרים ה-keyMaterial מוצפן (DPAPI), לכן הערך המוחזר הוא כמו שהוא בקובץ.
    """
    root = case_dir
    if os.path.basename(case_dir).lower() == "windows":
        root = os.path.dirname(case_dir)

    profiles_root = os.path.join(
        root, "ProgramData", "Microsoft", "Wlansvc", "Profiles", "Interfaces"
    )


    rows: List[Dict] = []

    if not os.path.isdir(profiles_root):
        return pd.DataFrame()

    for if_guid in os.listdir(profiles_root):
        if_dir = os.path.join(profiles_root, if_guid)
        if not os.path.isdir(if_dir):
            continue

        for name in os.listdir(if_dir):
            if not name.lower().endswith(".xml"):
                continue
            xml_path = os.path.join(if_dir, name)

            try:
                tree = ET.parse(xml_path)
                root = tree.getroot()
            except Exception:
                continue

            # מרחבי שמות ב-WLAN profiles עלולים לכלול namespace; לצורך פשטות נתעלם ממנו
            def find_text(path: str) -> str:
                el = root.find(path)
                return el.text if el is not None else ""

            # ניסיון עם namespace 'http://www.microsoft.com/networking/WLAN/profile/v1'
            ns = {"w": "http://www.microsoft.com/networking/WLAN/profile/v1"}

            def find_ns(path: str) -> str:
                el = root.find(path, ns)
                return el.text if el is not None else ""

            # קודם ננסה עם namespace, ואם ריק ננסה בלי
            profile_name = find_ns(".//w:name") or find_text(".//name")
            ssid = (
                find_ns(".//w:SSID/w:name")
                or find_text(".//SSID/name")
                or profile_name
            )
            key_material = (
                find_ns(".//w:MSM/w:security/w:sharedKey/w:keyMaterial")
                or find_text(".//MSM/security/sharedKey/keyMaterial")
            )

            rows.append(
                {
                    "interface_guid": if_guid,
                    "profile_xml": name,
                    "profile_name": profile_name,
                    "ssid": ssid,
                    "key_material": key_material,
                    "xml_path": xml_path,
                }
            )

    return pd.DataFrame(rows)


# =============================
# Main
# =============================
def run(case_dirs):
    for case_dir in case_dirs:
        process_case(case_dir)

def process_case(case_dir):
    try:
        if not os.path.isdir(case_dir):
            print(f"[!] הנתיב אינו תיקייה: {case_dir}")
            return

        system_hive_path = get_system_hive_path(case_dir)
        software_hive_path = get_software_hive_path(case_dir)
        print(f"[+] מחפש SYSTEM / SOFTWARE hives בנתיב: {case_dir}")
        print(f"[+] נתיב SYSTEM שנבחר:   {system_hive_path}")
        print(f"[+] נתיב SOFTWARE שנבחר: {software_hive_path}")

        usb_df, bt_df = extract_usb_bluetooth_from_system_hive(system_hive_path)
        wifi_df = extract_wifi_from_software_hive(software_hive_path)
        wifi_pw_df = extract_wifi_passwords_from_interfaces(case_dir)

        # איחוד מידע WiFi: פרופילים (SOFTWARE) + סיסמאות (Interfaces XML)
        if not wifi_df.empty and not wifi_pw_df.empty:
            wifi_combined = pd.merge(
                wifi_df,
                wifi_pw_df[["ssid", "key_material", "interface_guid"]],
                on="ssid",
                how="outer",
            )
        elif not wifi_df.empty:
            wifi_combined = wifi_df.copy()
            wifi_combined["key_material"] = ""
            wifi_combined["interface_guid"] = ""
        elif not wifi_pw_df.empty:
            wifi_combined = wifi_pw_df.copy()
        else:
            wifi_combined = pd.DataFrame()

        excel_path = get_excel_path(case_dir)
        print(f"[+] שומר קובץ Excel אל: {excel_path}")
        if "last_write" in usb_df.columns:
            usb_df = usb_df.sort_values("last_write", ascending=False)
        if "last_write" in bt_df.columns:
            bt_df = bt_df.sort_values("last_write", ascending=False)
        if "date_last_connected" in wifi_combined.columns:
            wifi_combined = wifi_combined.sort_values("date_last_connected", ascending=False)


        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            usb_df.to_excel(writer, sheet_name="USB_Devices", index=False)
            bt_df.to_excel(writer, sheet_name="Bluetooth_Devices", index=False)
            wifi_combined.to_excel(writer, sheet_name="WiFi_Combined", index=False)

        print(f"[+] Excel נוצר בהצלחה: {excel_path}")
    except Exception as e:
        print(f"[!] שגיאה בעיבוד מקרה: {case_dir} - {e}")
        return

def main():
    case_dirs = get_case_dirs()
    run(case_dirs)

if __name__ == "__main__":
    main()
