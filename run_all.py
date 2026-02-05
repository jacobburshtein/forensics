import web_data as browser_artifacts
import device_connections as device_connections


def main():
    print("\nהכנס נתיב (לדוגמה: C:\\ או C:\\Mount):")
    raw = input("> ")
    case_dirs = [
        p.strip().strip('"').strip("'")
        for p in raw.replace(";", ",").split(",")
        if p.strip()
    ]

    print("\n========== Browser Artifacts ==========\n")
    browser_artifacts.run(case_dirs)

    print("\n========== Device Connections ==========\n")
    device_connections.run(case_dirs)

    print("\n========== DONE ==========\n")


if __name__ == "__main__":
    main()
