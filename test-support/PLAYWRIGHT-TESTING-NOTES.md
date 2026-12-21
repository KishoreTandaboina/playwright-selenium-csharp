# Automation Testing Notes

## Test scope

The example browser tests in `tests/example.spec.ts` verify the title of
<https://playwright.dev/> and follow its “Get started” link to the documentation
introduction. They run against the hosted site rather than a local application.

## Conventions

- Keep tests in the configured `tests/` directory.
- Use Playwright Test's built-in `expect` assertions and locators.
- Prefer role-based locators for user-facing controls.
- Avoid application-specific fixtures, local storage seeds, and local-server
  setup unless the project gains a local application.
- A network connection is required to reach the test target.

Run the suite with `npx playwright test`; review its HTML report with
`npx playwright show-report`.
