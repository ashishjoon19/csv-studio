# CSV Studio web source

`CSV-Studio.html` (repo root) is generated from these files into one self-contained page.

    python3 web-src/build.py          # rebuild ../CSV-Studio.html
    node web-src/test/engine.test.js  # engine tests (CSV parsing, SQL, filters, cleaning)
    node web-src/test/xlsx.test.js    # writes a sample .xlsx to the temp folder

No dependencies. The page has a Content-Security-Policy that blocks all network access.
