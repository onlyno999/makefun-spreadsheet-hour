"""One Spreadsheet Formula That Saves an Hour.

The formula cleans a messy pasted email list in one spill: it trims
spaces, lowercases, drops blanks and duplicates, drops anything with
no @, and sorts. That is the hour of find-replace and dedupe by hand.
"""
import os

TEXT = """THE FORMULA (Google Sheets; Excel 365 identical)
=SORT(UNIQUE(FILTER(LOWER(TRIM(A2:A500)),ISNUMBER(SEARCH("@",A2:A500)))))

Paste raw addresses in A2:A500, put this in C2: the clean list spills
down column C. It trims, lowercases, drops blanks, duplicates and
anything with no @, then sorts: an hour of deduping by hand, gone.

EXAMPLE
A (pasted)         C (spills out)
  Bob@Mail.com     ana@mail.com
ana@mail.com       bob@mail.com
BOB@mail.com       cy@mail.com
(not an email)
 cy@mail.com

WHEN TO USE IT
Any sign-up, RSVP or customer list pasted from three places when you
need one clean mailing list.

ERROR CHECKLIST
- #CALC! / empty: no cell holds @, or A2:A500 misses your paste.
- #REF!: something sits in C3:C500 blocking the spill. Clear it.
- A name twice: copies differ past case/spaces (bob@ vs bob+news@).
  Different addresses; merge by hand.
- Over 499 rows: widen BOTH ranges (A2:A5000 twice) or the tail is
  silently ignored. Spaces-only cells drop with the blanks.
"""


def main():
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(TEXT)
    print(len(TEXT), "chars")


if __name__ == "__main__":
    main()
