using System;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using Xunit;

public sealed class SeleniumBrowserTests
{
    private const string Page = """
        <!doctype html>
        <title>Selenium Sample</title>
        <button id="save" onclick="document.getElementById('result').textContent = 'Saved'">Save</button>
        <p id="result"></p>
        """;

    [Fact]
    public void PageHasExpectedTitle()
    {
        var driver = CreateDriver();
        try
        {
            driver.Navigate().GoToUrl(ToDataUrl(Page));
            Assert.Equal("Selenium Sample", driver.Title);
        }
        finally
        {
            driver.Quit();
        }
    }

    [Fact]
    public void ButtonUpdatesPage()
    {
        var driver = CreateDriver();
        try
        {
            driver.Navigate().GoToUrl(ToDataUrl(Page));
            driver.FindElement(By.Id("save")).Click();

            Assert.Equal("Saved", driver.FindElement(By.Id("result")).Text);
        }
        finally
        {
            driver.Quit();
        }
    }

    private static IWebDriver CreateDriver()
    {
        var options = new ChromeOptions();
        options.AddArgument("--headless=new");
        return new ChromeDriver(options);
    }

    private static string ToDataUrl(string html) =>
        "data:text/html;charset=utf-8," + Uri.EscapeDataString(html);
}
