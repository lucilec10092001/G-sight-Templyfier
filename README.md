# G-Sight Templyfier

Templyfier turns G-Sight DataViz outputs into editable Excel toplines for consumer research studies. The interface is in English and the question detection supports English and French source wording. No consumer files or credentials are included in this repository.

## Internal server handoff

The deployment entry point is `app.py`. Check out the reviewed commit of this
repository into a release directory and run the commands below from its root.
Keep the repository directory structure, including the `templyfier/` package
and the application modules alongside `app.py`.

**Linux**

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
# After completing the server configuration below:
sh launch_server.sh
```

**Windows (PowerShell)**

```powershell
python -m venv .venv
& .\.venv\Scripts\python.exe -m pip install -r requirements.txt
# After completing the server configuration below:
.\launch_server.bat
```

GitHub Actions uses Python 3.11. The launchers enable server mode and require
`TEMPLYFIER_DATA_DIR`. Before starting, follow the
[internal server deployment guide](SERVER_DEPLOYMENT.md) to configure OIDC,
the user allowlist, a durable local data directory, and the HTTPS reverse proxy.
Configure Streamlit's auth secrets through IT's secret management. Keep actual
credentials, databases, and study exports outside version control.

Run `python -m unittest discover -v` using the virtual environment before
handoff. Record the deployed Git commit, then validate SSO and an approved
test export on the target server. The deployment guide also covers backup,
restore, and upgrades.

## CMI user guide

## Everyday workflow

1. Select every G-Sight output for the study and the matching CMR export. The CMR is required. A study may use one G-Sight workbook containing all splits or one workbook per split.
2. Confirm the study format and the few choices that change the workbook: Screeners, KPI Summary, benchmark reading, Mean decimals, and gap/delta columns.
3. Check the proposed split names and their G-Sight source file or worksheet. Templyfier uses `TOTAL` when no split is specified and reads native G-Sight filters such as `Search: S-15-Fabcon brand MO: Lenor` as `LENOR`.
4. Choose the default result rows by question type, review every question in one table, then generate the workbook. The existing safety checks still block incomplete or inconsistent configurations.

The sidebar only shows the four landmarks. Technical details and rare options no longer interrupt the main journey.

## One question review table

The main table contains the decisions that affect Excel:

- Keep or exclude a question;
- G-Sight source question;
- variable/item name and reusable group name;
- section and free-text stage;
- included splits;
- KPI Summary and KPI short label;
- question type and the metrics shown in Excel;
- a visible `Please check` status when recognition needs a CMI decision.

Search and filters change only the view; hidden questions remain in the output. Tick `Select` on adjacent or non-adjacent rows to apply one action to several questions: keep, exclude, rename variables/items or groups, set section, stage, included splits or metrics, and add or remove KPI Summary.

The table opens in the compact **Essentials** view. Keep, Edit together, Question type and Metrics are shown first, before the longer source and label fields. **Study mapping**, **KPI Summary** and **All columns** expose the remaining fields without forcing horizontal complexity on every user. To edit several questions, tick **Edit together** on those rows and change one selected cell: the value is copied immediately to every selected row. Editing without a selection changes only that question.

Question ordering is available in the collapsed **Change question order - optional** panel below the table. Multiple questions or groups can be selected and dragged. Moves remain in the browser until `Save order`, avoiding a Streamlit rerun after every movement. Sections and groups follow this saved question order in Excel.

Before generation, **Preview the final Excel** shows the planned worksheets and a simplified Excel-like view of sections, variables, result rows, products and delta columns. Scores remain blank until generation; the preview never invents consumer results.

Metric presets for Standard, Strength, CATA, Bipolar, Listing, Preference and Project-specific questions are always available before the table, even when a type is not currently detected. Every question then has an editable **Metrics** dropdown directly in its table row. Changing a question type applies that type's current preset automatically; the CMI can then adjust that one row without opening another editor or typing metric names.

## Benchmark and split handling

Benchmark identification is automatic. Manual benchmark selection is not shown in the standard journey. The two output layouts remain available:

- all benchmarks side by side on one worksheet per split;
- one worksheet per split and benchmark reading.

Any number of detected benchmarks is supported within Excel limits. Each comparison keeps its own scores, bases and significance. Missing benchmark exports are reported rather than invented.

Split names remain editable. Non-empty filters that cannot be parsed are marked for review and never silently become TOTAL. The exact G-Sight value after the filter delimiter is used where available.

Question wording alone never restricts a result to a similarly named split. A KPI such as `Yellow fit` therefore remains available in TOTAL and every applicable split even when a `YELLOW` split exists. Templyfier only pre-fills an included-split restriction when the wording explicitly targets an audience or comparison, for example `with Yumos Orkide` or `among Lenor users`.

For Paired studies, Templyfier first proposes adjacent Benchmark/Candidate pairs automatically. A compact optional mapping opens only when that assumption is unsafe, or when the CMI chooses to adjust it. It supports non-adjacent products, reversed pairs, unused extra products, and one shared benchmark compared with several candidates. Generation remains blocked until every Paired split has a valid mapping; no uncertain pair is silently invented.

Repeated products are supported in Paired, Monadic and CLT studies. The same product code, fragrance or displayed name may occur in several distinct G-Sight positions and remains a separate Excel column each time. Pair-specific CMR codes may also share one Fr-Land ID or formula identifier. Only a genuinely conflicting primary CMR code or an invalid mapping of one physical source column to both sides of the same pair remains blocked.

## Stages and multilingual projects

All validated result sheets are analysed, so WET, NEAT, DRY and unfamiliar stages can coexist in one source workbook. No question is discarded because its stage is unknown. `Unassigned` questions stay visible and can be mapped directly in the main table to any free-text stage such as Pre-wash, After application or Skin dry-down.

French and English wording is supported for common Standard, Strength/JAR, CATA, Preference, compared-to-current, Bipolar and Listing questions. Original IDs and source metrics remain unchanged. Unknown wording is kept for CMI review.

## Run locally

Run `install_and_launch.bat` for the first installation, then `launch_templyfier.bat` for later sessions. Python must already be installed. Dependencies are pinned in `requirements.txt`.

For an internal server deployment, follow the [server handoff instructions](#internal-server-handoff). The current public Streamlit release processes the current session only: drafts, persistent profiles and client memory are not shown.

## Validation

Version 105 makes every KPI Summary signal and legend Excel-safe, fixing the `IllegalCharacterError` identified by support diagnostic `TMP-D5607A6622`. See `CHANGES_v105.md` and `VALIDATION_v105.md`.

