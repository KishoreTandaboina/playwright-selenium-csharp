const { Builder, By } = require('selenium-webdriver');
const chrome = require('selenium-webdriver/chrome');

const page = `data:text/html;charset=utf-8,${encodeURIComponent(`
  <!doctype html>
  <title>Selenium Sample</title>
  <button id="save" onclick="document.getElementById('result').textContent = 'Saved'">Save</button>
  <p id="result"></p>
`)}`;

describe('Selenium browser sample', () => {
  let driver;

  beforeAll(async () => {
    const options = new chrome.Options().addArguments('--headless=new');
    driver = await new Builder().forBrowser('chrome').setChromeOptions(options).build();
  });

  afterAll(async () => {
    if (driver) {
      await driver.quit();
    }
  });

  beforeEach(async () => {
    await driver.get(page);
  });

  it('shows the expected title', async () => {
    expect(await driver.getTitle()).toBe('Selenium Sample');
  });

  it('button updates the page', async () => {
    await driver.findElement(By.id('save')).click();

    expect(await driver.findElement(By.id('result')).getText()).toBe('Saved');
  });
});
