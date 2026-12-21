# Selenium Test Support

This repository includes Selenium browser-test examples in Python, Java,
JavaScript, and C#/.NET. Selenium drives a real browser; it is **not** a test
runner. Each sample therefore uses a test framework to discover tests, run
setup and teardown, evaluate assertions, and report pass/fail results.

The samples use a small HTML page encoded as a `data:` URL. They do not need a
local application server or a public website. The two checks in each sample
verify that the page title is correct and that clicking **Save** changes the
page text to `Saved`.

## What runs each test

| Language   | Test framework                 | Sample location                                                              | Browser setup                                                                                                      |
| ---------- | ------------------------------ | ---------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| Python     | pytest                         | [`selenium-tests/python/pytest/`](../selenium-tests/python/pytest/)         | A pytest fixture starts headless Chrome for each test and quits it afterward.                                      |
| Python     | unittest                       | [`selenium-tests/python/unittest/`](../selenium-tests/python/unittest/)     | `setUpClass` starts headless Chrome; `setUp` loads the page before each test; `tearDownClass` closes Chrome. |
| Java       | JUnit 5 through Maven Surefire | [`selenium-tests/java/`](../selenium-tests/java/)                           | JUnit lifecycle methods start headless Chrome before each test, load the page, and close the driver afterward.     |
| JavaScript | Vitest                         | [`selenium-tests/javascript/vitest/`](../selenium-tests/javascript/vitest/) | Vitest hooks create a headless Chrome driver, load the page before each test, and quit afterward.                  |
| JavaScript | Jest                           | [`selenium-tests/javascript/jest/`](../selenium-tests/javascript/jest/)     | Jest hooks perform the same browser lifecycle using Jest's test and assertion APIs.                                |
| C#/.NET    | xUnit through `dotnet test`  | [`selenium-tests/dotnet/`](../selenium-tests/dotnet/)                       | Each test starts headless Chrome and quits the driver in `finally`. Results are written as TRX.                  |

Headless mode lets the browser tests run without displaying a browser window.
The WebDriver is created with Selenium's browser-specific APIs. Selenium
Manager, included with Selenium, can locate or obtain a compatible driver when
needed, but Chrome itself must be installed.

## Why there are two JavaScript config files

The project has two independent JavaScript test runners, and each requires its
own configuration format and command-line entry point:

- [`selenium.config.ts`](../selenium.config.ts) configures **Vitest**. It uses
  `defineConfig` from `vitest/config`, sets the repository root, includes only
  the Vitest Selenium sample, enables Vitest globals, and sets a 30-second test
  timeout.
- [`selenium.jest.config.ts`](../selenium.jest.config.ts) configures **Jest**.
  Jest uses its own CommonJS configuration object, `rootDir`, and
  `testEnvironment`; the config points Jest only at its matching Selenium
  sample and sets the same timeout.

These are not duplicate configs for Selenium. Selenium is used by both test
suites, but Jest and Vitest have different configuration APIs, discovery
rules, and result-reporting options. Keeping the configs separate avoids
forcing one runner to interpret another runner's settings and allows each
sample to be run independently. Both samples use CommonJS `.cjs` test files,
but their assertions and runner APIs differ.

The npm scripts select the matching config and runner:

```powershell
npm run test:selenium:jest
npm run test:selenium:vitest
```

In addition, [`test-support/log_test_execution.py`](../test-support/log_test_execution.py)
recognizes the `selenium` config naming convention. It reads the `runner`
field from the config; `selenium.config.ts` selects Vitest, while
`selenium.jest.config.ts` selects Jest. Each config's `testMatch` narrows
discovery to its corresponding sample, so the two runners do not execute the
same JavaScript test file.

## Running the samples

Run commands from the repository root. Install the relevant language
dependencies before running that language's examples:

```powershell
# Python dependencies for both pytest and unittest examples
python -m pip install -r selenium-tests/python/requirements.txt

# Python
python -m pytest selenium-tests/python/pytest
python -m unittest discover -s selenium-tests/python/unittest -p "test_*.py"

# Java (requires a JDK and Maven)
mvn -f selenium-tests/java/pom.xml test

# C#/.NET (requires the .NET 10 SDK)
dotnet test selenium-tests/dotnet/SeleniumBrowserTests.csproj

# JavaScript (requires Node.js and the project npm dependencies)
npm install
npm run test:selenium:jest
npm run test:selenium:vitest
```

The Python requirements include Selenium and pytest. The Java Maven project
declares Selenium Java and JUnit 5 as test dependencies and uses Surefire to run
JUnit tests. The .NET sample declares Selenium WebDriver, xUnit, and the
Microsoft test SDK in its project file. The JavaScript dependencies, including
`selenium-webdriver`, Jest, and Vitest, are declared in the root `package.json`.

## Running through the execution logger

The optional logger discovers supported test suites, runs them, and records
their results. Selenium test files are identified by their Selenium imports
and classified in the `browser` group with the `Browser (Selenium)` test type.
The logger delegates execution to pytest/unittest, Maven, `dotnet test`, Jest,
or Vitest; it does not install test dependencies, Chrome, or a WebDriver.

```powershell
python test-support/log_test_execution.py --list
python test-support/log_test_execution.py --groups browser --format html
```

The logger captures runner output and test results under
`Test-Execution-Logs/`. It uses JUnit XML for pytest, unittest, and Vitest;
Jest's JSON results for Jest; Maven Surefire reports for Java; and TRX reports
for .NET. The logger also has a small unittest-to-JUnit bridge so unittest
results can be consumed alongside the other suite reports.

### C# Selenuim Support

The minimal integration footprint is now  **two files in one `test-support/` folder** : the runner and its JSON configuration.

* The `runner` supports `--root` and `--config`, discovers .NET test projects, runs `dotnet test`, parses TRX results, and recognizes C# Selenium tests.
* `Spec configuration` can adapt spec directory/file conventions, IDs, statuses, and story patterns. Path/name overrides and test metadata enable spec/story traceability.
* Added a working `C# Selenium sample` and updated the `integration guide`.

## Prerequisites and common failures

- **Chrome is missing:** install Chrome. Headless mode removes the need to
  display a window but does not remove the browser dependency.
- **Driver startup fails:** check that Selenium can obtain/use a driver
  compatible with the installed Chrome version. The logger does not provision
  the browser or driver.
- **A Python import fails:** install `selenium-tests/python/requirements.txt`
  in the Python environment used to run the command.
- **A JavaScript package or config fails to load:** run `npm install` from the
  repository root, then use the command for the intended runner.
- **A .NET test project is not discovered:** make sure its `.csproj` declares
  `Microsoft.NET.Test.Sdk` (or `IsTestProject`) and contains test source files.
  The project must also restore and run with `dotnet test`.
- **TRX results are missing:** run `dotnet test` directly to surface build or
  test-host errors, and confirm the project has a test adapter such as xUnit's.
- **Maven is not found:** install Maven and a JDK, and ensure Maven is on
  `PATH`.
- **A test times out:** the JavaScript configs allow 30 seconds per test.
  Check browser startup and teardown, and confirm the selected config is for
  the intended runner.

For general logger behavior and other test types, see the
[test execution guide](../test-support/TEST-EXECUTION-GUIDE.md).
