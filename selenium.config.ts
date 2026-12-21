import { defineConfig } from 'vitest/config';

/**
 * Selenium sample test configuration.
 *
 * This file is discovered by test-support/log_test_execution.py and executed
 * with the configured JavaScript runner.
 */
const selenium = {
  runner: 'vitest',
  testDir: './selenium-tests/javascript/vitest',
  testMatch: ['selenium-tests/javascript/vitest/tests/**/*.test.cjs']
};

export default defineConfig({
  root: '.',
  test: {
    include: selenium.testMatch,
    globals: true,
    testTimeout: 30000
  }
});
