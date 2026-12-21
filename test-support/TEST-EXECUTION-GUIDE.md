# Test Execution Guide

The Automation project uses Playwright Test with TypeScript. Browser tests
are in [`tests/`](../tests/) and target <https://playwright.dev/>.

## Run tests

Run these commands from the project root:

```powershell
npm install
npx playwright install
npx playwright test
```

To run one browser project or open a visible browser:

```powershell
npx playwright test --project=chromium
npx playwright test --headed
```

The HTML report is available after a test run:

```powershell
npx playwright show-report
```

For the full Playwright prerequisites, browser installation options,
configuration details, and troubleshooting, see the
[Playwright Test Support guide](../docs/playwright-execution.md).

Tests visit the hosted Playwright website directly. They need internet access;
there is no local app server to start. Install browsers again with
`npx playwright install` if Playwright reports that a browser is missing.

## Optional result logging

The repository includes a general-purpose logger that discovers test suites
and writes execution evidence under `Test-Execution-Logs/`. For this project,
the discovered Playwright suite is assigned to the `browser` group:

```powershell
python test-support/log_test_execution.py --list
python test-support/log_test_execution.py --groups browser --format html
```

No project specs are present, so logger output is categorized as unmapped.
Running Playwright directly is sufficient for ordinary development.

## Selenium tests

For an explanation of the Selenium samples, JavaScript runner configs, and
execution/reporting flow, see the [Selenium Test Support guide](../docs/selenium-execution.md).

The logger recognizes Selenium imports in Python, Maven, Vitest, Jest, and
.NET test suites. Selenium is a browser automation library, not a test runner,
so each suite still runs through its configured framework:

| Ecosystem | Discovery and execution |
| --- | --- |
| Python | `test_*.py` or `*_test.py` files run through pytest or unittest |
| Java | Maven aggregator projects and standalone Maven projects with Java test sources |
| JavaScript/TypeScript | Vitest or Jest config files |
| C#/.NET | Test `.csproj` projects using `Microsoft.NET.Test.Sdk` or `IsTestProject`, run with `dotnet test` |

Detected Selenium suites are assigned to the `browser` group, and Selenium test
cases are labeled `Browser (Selenium)`. Run them with:

```powershell
python test-support/log_test_execution.py --groups browser --format html
```

Install the project's test-framework and Selenium dependencies, plus a
compatible browser and WebDriver setup, before running the logger. It does not
install Selenium, browsers, or drivers. Java tests need Maven to produce
Surefire/Failsafe reports; .NET tests require a compatible SDK and test adapter
and produce TRX results; Jest uses Jest's built-in JSON results output.

Runnable samples are under [`selenium-tests/`](../selenium-tests/), with
pytest, unittest, Maven/JUnit, Jest, Vitest, and xUnit/.NET examples. They use
small inline HTML data pages, so they do not depend on a public website. Chrome
must be installed; Selenium Manager can obtain a matching driver when needed.
The JavaScript Vitest sample is configured through
[`selenium.config.ts`](../selenium.config.ts), similar to
[`playwright.config.ts`](../playwright.config.ts).
The JavaScript Jest sample is configured through
[`selenium.jest.config.ts`](../selenium.jest.config.ts).

Run the samples directly:

```powershell
python -m pip install -r selenium-tests/python/requirements.txt
python -m pytest selenium-tests/python/pytest
python -m unittest discover -s selenium-tests/python/unittest -p "test_*.py"
mvn -f selenium-tests/java/pom.xml test
dotnet test selenium-tests/dotnet/SeleniumBrowserTests.csproj
npm install
npm run test:selenium:jest
npm run test:selenium:vitest
```

Or discover them together with the logger:

```powershell
python test-support/log_test_execution.py --list
python test-support/log_test_execution.py --groups browser --format html
```

### Embed the logger in an application repository

The smallest runtime integration is the `test-support/` folder containing
`log_test_execution.py` and `test-execution.config.json`. Copy those two files
into the application's `test-support/` folder, then customize the JSON for
project paths and spec conventions. Python 3.10 or later is required. Install
`openpyxl` to write Excel reports; use `--format html` to avoid that optional
dependency.

The default project root is the parent of `test-support/`. If the support
folder is stored elsewhere, pass `--root` and optionally `--config`:

```powershell
python tools\test-support\log_test_execution.py --root . --config .\tools\test-support\test-execution.config.json --list
```

Use the project-root-relative `specs_dir`, `output_dir`, and `exclude_paths`
settings to keep project-specific details in configuration rather than editing
the runner.

### Configure spec-driven traceability

The defaults continue to support folders such as
`specs/2026-001-feature/spec.md` with optional `tasks.md`, frontmatter fields
`id`, `status`, and `title`, and Markdown user-story headings. Adapt the
`spec_*` and `story_*_pattern` settings when a project uses different names,
IDs, or story headings. The spec directory regex must capture its ID in a
named `id` group (or first capture group).

Use `spec_overrides` to associate a test path or test name with a spec, and
`story_overrides` to associate a test path or test name with story IDs. For
example:

```json
{
  "spec_overrides": [
    { "match": "tests/**/LoginTests.cs", "spec_id": "AUTH-42", "spec_name": "Authentication" }
  ],
  "story_overrides": [
    { "match": "tests/**/LoginTests.cs", "story_ids": ["US-1"] }
  ]
}
```

Test names can also carry IDs: the configured `spec_id_pattern` maps a
recognized spec ID to a discovered spec, and `story_token_pattern` extracts
story IDs from test names and source filenames. Path references in spec
Markdown and task-to-test links remain supported. Glob `*` patterns match
across directory separators.
