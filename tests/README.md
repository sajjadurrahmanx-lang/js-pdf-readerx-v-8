# Tests for the PDF Reader

Browser tests that open the real app in Chromium.

## Run

```
pip install playwright
python -m playwright install chromium
python -m unittest tests/test_app.py -v
```

Run it from the project folder. The tests start a small local web server on a free port,
so no setup is needed. The libraries are downloaded from jsDelivr, as the app does.

To run offline, put the npm packages in a folder (`<name>@<version>/...`) and set
`PDFR_LOCAL_MODS` to that folder.

## What is covered

- page load: no JavaScript error and no Content-Security-Policy violation
- version in `app.js` matches `sw.js`; every library has an integrity hash; every tool has an icon
- every tool in the menu runs without a JavaScript error
- CSV → PDF, Word → PDF, long text → PDF (several pages), picture → PDF, and opening the made PDF

## Adding a test

Add a method named `test_...` to `AppTests`. Use `self.open_app()` to get a page and
the list of JavaScript errors. Put any sample file in the test itself (see `make_minimal_docx`).
