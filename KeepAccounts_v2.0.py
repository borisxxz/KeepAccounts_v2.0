"""Compatibility launcher for the original MickLife v2.0 workbook layout.

Original project: https://github.com/MickLife/KeepAccounts_v2.0
This launcher always asks for a new destination and never edits the source.
"""

from keep_accounts_offline import main


if __name__ == "__main__":
    raise SystemExit(main(template_mode=True))
