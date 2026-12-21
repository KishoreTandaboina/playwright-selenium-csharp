package samples.selenium;

import java.nio.charset.StandardCharsets;
import java.util.Base64;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;

import static org.junit.jupiter.api.Assertions.assertEquals;

class BrowserTest {
    private static final String PAGE = """
            <!doctype html>
            <title>Selenium Sample</title>
            <button id="save" onclick="document.getElementById('result').textContent = 'Saved'">Save</button>
            <p id="result"></p>
            """;

    private WebDriver driver;

    @BeforeEach
    void startBrowser() {
        ChromeOptions options = new ChromeOptions();
        options.addArguments("--headless=new");
        driver = new ChromeDriver(options);
        String page = Base64.getEncoder().encodeToString(PAGE.getBytes(StandardCharsets.UTF_8));
        driver.get("data:text/html;charset=utf-8;base64," + page);
    }

    @AfterEach
    void stopBrowser() {
        if (driver != null) {
            driver.quit();
        }
    }

    @Test
    void pageHasExpectedTitle() {
        assertEquals("Selenium Sample", driver.getTitle());
    }

    @Test
    void buttonUpdatesPage() {
        driver.findElement(By.id("save")).click();

        assertEquals("Saved", driver.findElement(By.id("result")).getText());
    }
}
