"""One spreadsheet formula that saves an hour of list cleaning."""

import os

ENTRY = """THE FORMULA (Google Sheets; Excel 365 identical)
=SORT(UNIQUE(FILTER(LOWER(TRIM(A2:A500)),ISNUMBER(SEARCH("@",A2:A500)))))

Paste messy addresses in A2:A500, put the formula in C2. A clean
list spills down column C: trimmed, lowercased, blanks and
duplicates removed, anything without @ dropped, sorted A-Z.
That is the hour of find-replace and dedupe, gone — and it
updates itself whenever a fresh list is pasted in.

EXAMPLE: " Bob@Mail.com", ana@mail.com, BOB@mail.com,
"(not an email)", " cy@mail.com" spill out as ana@mail.com,
bob@mail.com, cy@mail.com.

USE IT for any sign-up, RSVP or customer list pasted from three
places when you need one clean mailing list.

FIXES
- #CALC!/empty: no @ anywhere, or A2:A500 misses your paste.
- #REF!: clear whatever blocks the spill in C3:C500.
- A name twice: copies differ past case/spaces (bob@ vs
  bob+news@). Different addresses; merge by hand.
- Over 499 rows: widen BOTH ranges to A2:A5000 or the tail is
  silently ignored.
"""


def main():
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(ENTRY)
    print(len(ENTRY), "chars")


if __name__ == "__main__":
    main()
