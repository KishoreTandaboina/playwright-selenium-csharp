# Playwright Test Support

This repository uses Playwright Test with TypeScript to run browser end-to-end
tests. The example test in [`tests/example.spec.ts`](../tests/example.spec.ts)
visits the public Playwright website: it checks the page title and follows the
“Get started” link to the documentation introduction. There is no local
application server, backend, or test data to set up; a working internet
connection is required.

## Required software

- **Node.js and npm**, installed and available on `PATH`. Use a Node.js release
  supported by the installed Playwright package.
- **Project npm dependencies**, including `@playwright/test`, installed from
  the repository root.
- **Playwright browser binaries** for the browser projects you intend to run.
  The configuration includes Chromium, Firefox, and WebKit. Playwright
  downloads and manages these browser builds; installing a browser binary is
  separate from installing the npm package.
- **Operating-system browser dependencies** where applicable. On Linux, use
  Playwright's `--with-deps` option if required system libraries are missing.

The test target is hosted at `https://playwright.dev/`, so it must also be
reachable from the machine running the tests.

## Install and run

Run commands from the repository root:

```powershell
# Install the dependencies declared by package.json
npm install

# Install all browsers configured in playwright.config.ts
npx playwright install

# Run all tests in all configured browser projects
npx playwright test
```

The configured browser projects are Chromium, Firefox, and WebKit. To install
only one browser and run only that project:

```powershell
npx playwright install chromium
npx playwright test --project=chromium
```

To run a specific test file, open a visible browser, or use the interactive
test UI:

```powershell
npx playwright test tests/example.spec.ts
npx playwright test --headed
npx playwright test --ui
```

The test configuration is in [`playwright.config.ts`](../playwright.config.ts).
It discovers tests under `tests/`, uses `https://playwright.dev/` as the base
URL, runs files in parallel, and generates an HTML report. In CI
(`CI` environment variable set), it retries failed tests twice and limits
execution to one worker. Traces are collected on the first retry.

## Review results

Playwright writes its HTML report and test artifacts to its default output
locations. Open the HTML report after a run with:

```powershell
npx playwright show-report
```

For failures, inspect the test output and report attachments (such as traces)
before rerunning. The reporter and retry behavior are configured in
[`playwright.config.ts`](../playwright.config.ts).

## Optional execution logger

The repository also includes a logger that discovers configured test suites,
runs them, and records execution evidence under `Test-Execution-Logs/`. It
classifies the Playwright suite as a browser end-to-end suite. The logger
invokes Playwright with list and JUnit reporters so it can capture test cases
and outcomes; this is separate from the HTML reporter used by a direct run.

```powershell
python test-support/log_test_execution.py --list
python test-support/log_test_execution.py --groups browser --format html
```

The logger does not install Node.js dependencies or browser binaries. Install
the prerequisites above first. For Selenium suites and the logger's broader
behavior, see the [test execution guide](../test-support/TEST-EXECUTION-GUIDE.md)
and [Selenium Test Support](./selenium-execution.md).

## Troubleshooting

- **Playwright command or package is missing:** run `npm install` from the
  repository root and confirm Node.js/npm are available.
- **A browser executable is missing:** run `npx playwright install` or install
  only the selected browser, such as `npx playwright install chromium`.
- **Missing Linux shared libraries:** install the platform dependencies using
  `npx playwright install --with-deps` on a supported Linux environment.
- **Navigation or test timeouts:** confirm internet access to
  `https://playwright.dev/` and rerun after checking the target is reachable.
- **A browser-specific failure:** confirm that browser's Playwright-managed
  binary is installed, then run that project alone with
  `npx playwright test --project=<project-name>`.

For current test scope and conventions, see
[`PLAYWRIGHT-TESTING-NOTES.md`](../test-support/PLAYWRIGHT-TESTING-NOTES.md)
and [`TESTING-LIFECYCLE.md`](../test-support/TESTING-LIFECYCLE.md).
