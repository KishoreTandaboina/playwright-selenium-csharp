/**
 * Selenium sample Jest configuration.
 *
 * This file is discovered by test-support/log_test_execution.py and executed
 * with the configured JavaScript runner.
 */
const selenium = {
  runner: 'jest',
  testDir: './selenium-tests/javascript/jest',
  testMatch: ['selenium-tests/javascript/jest/tests/**/*.test.cjs']
};

const config = {
  rootDir: '.',
  testEnvironment: 'node',
  testMatch: [`<rootDir>/${selenium.testMatch[0]}`],
  testTimeout: 30000
};

module.exports = config;
