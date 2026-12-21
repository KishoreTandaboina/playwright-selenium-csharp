# Testing Lifecycle

Use this short workflow to keep Automation tests consistent with the
project:

1. **Review the target.** Tests in `tests/` exercise the public Playwright
   website at <https://playwright.dev/>. Confirm the intended page and
   user-visible behavior before adding assertions.
2. **Add or update a test.** Follow the existing Playwright Test patterns and
   use accessible roles and labels where practical.
3. **Run the relevant checks.** Run `npx playwright test`, or select a
   browser with `npx playwright test --project=chromium`.
4. **Review evidence.** Inspect failures and traces, then use
   `npx playwright show-report` to review the HTML report.
5. **Keep this guidance current.** Update the test notes when the target site,
   test scope, or browser setup changes.

The suite depends on network access to the hosted target and does not use a
local app server, backend, or seeded application state.
