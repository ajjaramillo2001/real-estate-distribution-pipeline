# ===== imports =====
import argparse
from pathlib import Path

import win32com.client as win32

from config import load_config


# ===== paths and constants =====
SHARE = load_config()["share"]  # the network folder that Z: points to
XL_EXCEL_LINKS = 1              # Excel's code for links to other workbooks


# ===== defs =====
def fixed_link(link):
    """Return the share path for a link Excel moved to C:, or None if the link is fine.
    Example: C:\\Management\\AB Park\\x.xls -> \\\\server\\share\\Management\\AB Park\\x.xls
    """
    lower = link.lower()
    share_folder = "c:\\" + SHARE.rstrip("\\").split("\\")[-1].lower() + "\\"   # C: copy of the share's folder
    if lower.startswith(share_folder):
        return SHARE + link[len(share_folder) - 1:]   # also fixes the extra share-name folder
    if lower.startswith("c:\\"):
        return SHARE + link[2:]                      # drop "C:" and keep "\Management\..."
    return None


def main():
    parser = argparse.ArgumentParser(description="Point external links Excel moved to C: back at the share.")
    parser.add_argument("--folder", required=True, help="Folder of rolled workbooks")
    parser.add_argument("--apply", action="store_true", help="Change links and save. Without it, only list them.")
    args = parser.parse_args()

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    total = 0
    try:
        for path in sorted(Path(args.folder).glob("*.xls")):
            wb = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=not args.apply)
            try:
                for link in wb.LinkSources(XL_EXCEL_LINKS) or ():
                    new = fixed_link(link)
                    if new is None:
                        continue
                    if not Path(new).exists():
                        print(f"{path.name}: SKIPPED, file not found: {new}")
                        continue
                    total += 1
                    print(f"{path.name}: {link}\n    -> {new}")
                    if args.apply:
                        try:
                            wb.ChangeLink(link, new, XL_EXCEL_LINKS)
                        except Exception as err:
                            print(f"    FAILED: {err}")
                if args.apply:
                    wb.Save()
            finally:
                wb.Close(SaveChanges=False)
    finally:
        excel.Quit()

    mode = "changed" if args.apply else "found (dry run, nothing saved)"
    print(f"{total} links {mode}")


# ===== output =====
if __name__ == "__main__":
    main()