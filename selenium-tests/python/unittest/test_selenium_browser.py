import unittest
from urllib.parse import quote

from selenium import webdriver
from selenium.webdriver.common.by import By

PAGE = """<!doctype html>
<title>Selenium Sample</title>
<button id="save" onclick="document.getElementById('result').textContent = 'Saved'">Save</button>
<p id="result"></p>
"""


class SeleniumBrowserTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        options = webdriver.ChromeOptions()
        options.add_argument("--headless=new")
        cls.driver = webdriver.Chrome(options=options)

    @classmethod
    def tearDownClass(cls):
        cls.driver.quit()

    def setUp(self):
        self.driver.get("data:text/html;charset=utf-8," + quote(PAGE))

    def test_page_has_expected_title(self):
        self.assertEqual(self.driver.title, "Selenium Sample")

    def test_button_updates_page(self):
        self.driver.find_element(By.ID, "save").click()

        self.assertEqual(self.driver.find_element(By.ID, "result").text, "Saved")
