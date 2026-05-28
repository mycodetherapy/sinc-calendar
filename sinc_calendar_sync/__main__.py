import argparse

from .sync import sync_calendar_to_excel


def main() -> None:
    ap = argparse.ArgumentParser(
        prog="sinc-calendar-sync",
        description="Sync Yandex Calendar export (html.xml) into an Excel time tracking sheet.",
    )
    ap.add_argument("url", help="Yandex Calendar export URL (html.xml).")
    ap.add_argument("xlsx_path", help="Path to the Excel file to update.")
    ap.add_argument(
        "--sheet",
        default="Time Tracking",
        help='Sheet name to update (default: "Time Tracking").',
    )
    ap.add_argument(
        "--fio",
        default="Даша Мысина",
        help='FIO value to write (default: "Даша Мысина").',
    )
    ap.add_argument("--timeout", type=int, default=30, help="HTTP timeout in seconds.")
    args = ap.parse_args()

    stats = sync_calendar_to_excel(
        url=args.url,
        xlsx_path=args.xlsx_path,
        sheet_name=args.sheet,
        fio=args.fio,
        timeout_s=args.timeout,
    )
    print(
        "Done. "
        f"events={stats['events']} inserted={stats['inserted']} updated={stats['updated']}"
    )


if __name__ == "__main__":
    main()

