# CommandSheet Data Analyst

The GitHub Pages version is fully local and browser-based. It reads XLSX and CSV, profiles data, proposes reversible fixes, generates charts and exact query answers, and exports a cleaned values-only workbook or a formula-preserving reviewed original.

For Python/Pandas and legacy XLS support:
1. Download repository source.
2. Install Python 3 and run `pip install -r requirements-analyst.txt`.
3. Run `python analyst_server.py`.
4. Open http://127.0.0.1:8765/analyst.html.

To enable optional AI question interpretation, set the OPENAI_API_KEY environment variable before starting the server. Optionally set OPENAI_MODEL. Use the consent checkbox in Data Analyst before sending a question. Only the question and column labels are transmitted to the AI provider; the spreadsheet rows remain local. The server executes validated, whitelisted Pandas aggregations, not model-generated Python code. Do not expose the local server to the public Internet. Legacy XLS conversion is values-only.
