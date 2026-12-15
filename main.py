"""One spreadsheet formula that saves an hour of list cleaning."""

import os

ENTRY = """THE FORMULA (Google Sheets; Excel 365 identical)
=SORT(UNIQUE(FILTER(LOWER(TRIM(A2:A500)),ISNUMBER(SEARCH("@",A2:A500)))))

Paste the messy addresses in A2:A500 and put the formula in C2.
A clean list spills down column C: trimmed, lowercased, blanks and
duplicates removed, anything without @ dropped, then sorted A-Z.
That replaces an hour of find-replace, dedupe and sorting by hand,
and it updates itself every time somebody pastes a fresh list in.

EXAMPLE
A (pasted)         C (spills out)
  Bob@Mail.com     ana@mail.com
ana@mail.com       bob@mail.com
BOB@mail.com       cy@mail.com
(not an email)
 cy@mail.com

WHEN TO USE IT
Any sign-up, RSVP or customer list pasted from three places when
you need one clean mailing list before you send anything.

TROUBLESHOOTING
- #CALC! or empty: no cell holds @, or A2:A500 misses your paste.
- #REF!: something in C3:C500 blocks the spill. Clear that column.
- A name twice: the copies differ past case or spaces, e.g.
  bob@x.com vs bob+news@x.com. Different addresses; merge by hand.
- Over 499 rows: widen BOTH ranges to A2:A5000, or the tail is
  silently ignored. Spaces-only cells drop with the blanks.
- Want a count first? Wrap it: =COUNTA(SORT(UNIQUE(FILTER(...))))
  tells you how many unique addresses survive before you mail.
"""


def main():
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(ENTRY)
    print(len(ENTRY), "chars")


if __name__ == "__main__":
    main()
