from urllib.parse import quote

import pytest
from selenium import webdriver
from selenium.webdriver.common.by import By

PAGE = """<!doctype html>
<title>Selenium Sample</title>
<button id="save" onclick="document.getElementById('result').textContent = 'Saved'">Save</button>
<p id="result"></p>
"""


@pytest.fixture
def driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    browser = webdriver.Chrome(options=options)
    yield browser
    browser.quit()


def open_sample(driver):
    driver.get("data:text/html;charset=utf-8," + quote(PAGE))


def test_page_has_expected_title(driver):
    open_sample(driver)

    assert driver.title == "Selenium Sample"


def test_button_updates_page(driver):
    open_sample(driver)
    driver.find_element(By.ID, "save").click()

    assert driver.find_element(By.ID, "result").text == "Saved"
