# Automation Test Support

This folder contains optional guidance and a result logger for the Automation
project. The browser tests in [`tests/`](../tests/) exercise the hosted
Playwright website at <https://playwright.dev/>; no local application server,
backend, or test-data seeding is required.

The optional logger can also discover Selenium tests in Python, Maven, Vitest,
Jest, and .NET test suites. Selenium tests use their configured framework and
require the project's Selenium, browser, and driver prerequisites; see the
[test execution guide](./TEST-EXECUTION-GUIDE.md#selenium-tests).

| File | Purpose |
| --- | --- |
| [TEST-EXECUTION-GUIDE.md](./TEST-EXECUTION-GUIDE.md) | Run browser tests and optionally log results |
| [Playwright Test Support](../docs/playwright-execution.md) | Playwright prerequisites, execution, browser setup, and reporting |
| [Selenium Test Support](../docs/selenium-execution.md) | Selenium execution, runner configs, prerequisites, and result logging |
| [TESTING-LIFECYCLE.md](./TESTING-LIFECYCLE.md) | Keep tests and project guidance aligned |
| [PLAYWRIGHT-TESTING-NOTES.md](./PLAYWRIGHT-TESTING-NOTES.md) | Current project test scope and conventions |
| [test-execution.config.json](./test-execution.config.json) | Settings for the optional test-result logger |
| [log_test_execution.py](./log_test_execution.py) | Discovers, runs, and records test suites |
| [`selenium-tests/`](../selenium-tests/) | Selenium examples for pytest, unittest, Maven/JUnit, Jest, Vitest, and xUnit/.NET |

For integration into another application, copy `log_test_execution.py` and
`test-execution.config.json` into its `test-support/` folder. Python 3.10+ is
required; `openpyxl` is optional for Excel reports. See the [integration and
spec traceability guide](./TEST-EXECUTION-GUIDE.md#embed-the-logger-in-an-application-repository).

## Quick start

Run commands from the project root:

```powershell
npm install
npx playwright install
npx playwright test
npx playwright show-report
```

The tests navigate directly to `https://playwright.dev/`. They require network
access to that site and do not start a local server.
