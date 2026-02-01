package page;
import java.awt.AWTException;
import java.awt.Robot;
import java.awt.Toolkit;
import java.awt.datatransfer.StringSelection;
import java.awt.event.KeyEvent;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Paths;
import java.time.Duration;
import java.util.Properties;
import org.apache.commons.io.FileUtils;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.devtools.DevTools;
import org.openqa.selenium.edge.EdgeDriver;
import org.openqa.selenium.edge.EdgeDriverService;
import org.openqa.selenium.edge.EdgeOptions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.ITestResult;
import com.aventstack.extentreports.ExtentReports;
import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.reporter.ExtentSparkReporter;
import com.aventstack.extentreports.reporter.configuration.Theme;
public class planisware_setUpEnvironment {
	public static ExtentReports extent = planisware_ExtentReportManager.getInstance();
	public static ExtentSparkReporter spark = new ExtentSparkReporter("target/Spark.html");
	public static ExtentTest test;
	private static ThreadLocal<WebDriver> webDriver = new ThreadLocal<>();
	protected static ThreadLocal<WebDriverWait> waitForWebDriver = new ThreadLocal<>();
	protected static Properties prop = new Properties();
	protected static DevTools dev = null;
	EdgeOptions edgeOptions = new EdgeOptions();
	File driverFileForLocal = new File(System.getProperty("user.dir") + "\\drivers\\msedgedriver.exe");
	File driverFileForRemote = new File("/opt/jenkins/edgedriver/msedgedriver");
	public static WebDriver getDriver() {
		return webDriver.get();
	}
	public static WebDriverWait getWait() {
		return getWaitForWebDriver().get();
	}
	public static void setDriver(WebDriver driver) {
		webDriver.set(driver);
	}
	public static void setWait(WebDriverWait wait) {
		getWaitForWebDriver().set(wait);
	}
	public static void removeDriver() {
		webDriver.remove();
		getWaitForWebDriver().remove();
	}
	public void setUp() {
		try {
			spark.config().setTheme(Theme.DARK);
			spark.config().setDocumentTitle("Planisware_Project");
			extent.attachReporter(spark);
			// Set up Edge WebDriver
			//System.setProperty("webdriver.edge.driver", System.getProperty("user.dir") + "\\drivers\\msedgedriver.exe");
			// System.setProperty("webdriver.edge.driver", System.getProperty("user.dir") +
			// "\\drivers\\msedgedriver.exe");
			FileInputStream ip = new FileInputStream(
					System.getProperty("user.dir") + "//src//test//resources//Setup.properties");
			prop.load(ip);
			Thread.sleep(2000);
			String environment = prop.getProperty("Environment");
			String modeOfExecution = prop.getProperty("ExecutionMode");
			if (environment.equalsIgnoreCase("QA") && modeOfExecution.equalsIgnoreCase("Remote")) {
				edgeOptions.addArguments("--headless=new");
				edgeOptions.addArguments("--start-maximized");
				edgeOptions.addArguments("--window-size=1920,1080");
				edgeOptions.addArguments("--remote-allow-origins=*");
				edgeOptions.addArguments(
						"--user-agent=--user-agent=\"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36\"");
				edgeOptions.addArguments("--proxy-server=http://restrictedproxy.connect.te.com:80");
				// Ensure executable permission
				driverFileForRemote.setExecutable(true);
				EdgeDriverService service = new EdgeDriverService.Builder().usingDriverExecutable(driverFileForRemote)
						.usingAnyFreePort().build();
				// Launch Edge Browser
				WebDriver driver = new EdgeDriver(service, edgeOptions);
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));
				setWait(wait);
				setDriver(driver);
				driver.get("https://te-connectivity-test.planisware.live");
				Thread.sleep(2000);
				System.out.println("Entered the Planisware QA Environment url");
				driver.manage().window().maximize();
				System.out.println("Maximized the browser");
				driver.manage().window().fullscreen();
				System.out.println("Full screen mode");
				Thread.sleep(2000);
				WebElement username = driver.findElement(By.xpath("//input[@name='loginfmt']"));
				username.sendKeys(prop.getProperty("Username"));
				System.out.println("Entered the Username");
				Thread.sleep(3000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement next = driver.findElement(By.xpath("//input[@type='submit']"));
				next.click();
				Thread.sleep(10000);
				System.out.println("Clicked on Next button");
				System.out.println(driver.findElement(By.xpath("//input[@id='passwordInput']")).getText());
				WebElement password = driver.findElement(By.xpath("//input[@id='passwordInput']"));
				password.sendKeys(prop.getProperty("Password"));
				System.out.println("Entered the Password");
				Thread.sleep(3000);
				System.out.println(driver.findElement(By.xpath("(//span[@id='submitButton'])[1]")).getText());
				WebElement signIn = driver.findElement(By.xpath("//span[text()='Sign in']"));
				signIn.click();
				System.out.println("Clicked on SignIn button");
				Thread.sleep(3000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement yesButton = driver.findElement(By.xpath("//input[@type='submit']"));
				yesButton.click();
				Thread.sleep(5000);
			} else if (environment.equalsIgnoreCase("STAGE") && modeOfExecution.equalsIgnoreCase("Remote")) {
				edgeOptions.addArguments("--headless=new");
				edgeOptions.addArguments("--start-maximized");
				edgeOptions.addArguments("--remote-allow-origins=*");
				edgeOptions.addArguments(
						"--user-agent=--user-agent=\"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36\"");
				edgeOptions.addArguments("--proxy-server=http://restrictedproxy.connect.te.com:80");
				// Ensure executable permission
				driverFileForRemote.setExecutable(true);
				EdgeDriverService service = new EdgeDriverService.Builder().usingDriverExecutable(driverFileForRemote)
						.usingAnyFreePort().build();
				// Launch Edge Browser
				WebDriver driver = new EdgeDriver(service, edgeOptions);
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));
				setWait(wait);
				setDriver(driver);
				driver.get("https://te-connectivity-uat1.planisware.live");
				Thread.sleep(2000);
				System.out.println("Entered the Planisware QA Environment url");
				driver.manage().window().maximize();
				System.out.println("Maximized the browser");
				Thread.sleep(2000);
				WebElement username = driver.findElement(By.xpath("//input[@name='loginfmt']"));
				username.sendKeys(prop.getProperty("Username"));
				System.out.println("Entered the Username");
				Thread.sleep(1000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement next = driver.findElement(By.xpath("//input[@type='submit']"));
				next.click();
				Thread.sleep(2000);
				System.out.println("Clicked on Next button");
				System.out.println(driver.findElement(By.xpath("//input[@id='passwordInput']")).getText());
				WebElement password = driver.findElement(By.xpath("//input[@id='passwordInput']"));
				password.sendKeys(prop.getProperty("Password"));
				System.out.println("Entered the Password");
				Thread.sleep(1000);
				System.out.println(driver.findElement(By.xpath("(//span[@id='submitButton'])[1]")).getText());
				WebElement signIn = driver.findElement(By.xpath("//span[text()='Sign in']"));
				signIn.click();
				System.out.println("Clicked on SignIn button");
				Thread.sleep(2000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement yesButton = driver.findElement(By.xpath("//input[@type='submit']"));
				yesButton.click();
				Thread.sleep(5000);
			} else if (environment.equalsIgnoreCase("QA") && modeOfExecution.equalsIgnoreCase("Local")) {
				edgeOptions.addArguments("--inprivate");
				edgeOptions.addArguments("--start-maximized");
				edgeOptions.addArguments(
						"--user-agent=--user-agent=\"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36\"");
				edgeOptions.addArguments("--proxy-server=http://restrictedproxy.connect.te.com:80");
				// Ensure executable permission
				driverFileForLocal.setExecutable(true);
				EdgeDriverService service = new EdgeDriverService.Builder().usingDriverExecutable(driverFileForLocal)
						.usingAnyFreePort().build();
				// Launch Edge Browser
				WebDriver driver = new EdgeDriver(service, edgeOptions);
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));
				setWait(wait);
				setDriver(driver);
				driver.get("https://te-connectivity-test.planisware.live/app/");
				driver.manage().window().maximize();
				Thread.sleep(5000);
				Thread.sleep(5000);
				Thread.sleep(4000);
				WebElement username = driver.findElement(By.xpath("//input[@name='loginfmt']"));
				username.sendKeys(prop.getProperty("Username"));
				System.out.println("Entered the Username");
				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//input[@type='submit']")));
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement next = driver.findElement(By.xpath("//input[@type='submit']"));
				next.click();
				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//input[@id='passwordInput']")));
				System.out.println(driver.findElement(By.xpath("//input[@id='passwordInput']")).getText());
				WebElement password = driver.findElement(By.xpath("//input[@id='passwordInput']"));
				password.sendKeys(prop.getProperty("Password"));
				System.out.println("Entered the Password");
				Thread.sleep(3000);
				Thread.sleep(4000);
				Thread.sleep(3000);
				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//span[text()='Sign in']")));
				WebElement signIn = driver.findElement(By.xpath("//span[text()='Sign in']"));
				signIn.click();
				System.out.println("Clicked on SignIn button");
				Thread.sleep(2000);
				Thread.sleep(3000);
				Thread.sleep(4000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement yesButton = driver.findElement(By.xpath("//input[@type='submit']"));
				yesButton.click();
				Thread.sleep(5000);
				Thread.sleep(5000);
				Thread.sleep(40000);
			} else if (environment.equalsIgnoreCase("STAGE") && modeOfExecution.equalsIgnoreCase("Local")) {
				edgeOptions.addArguments("--inprivate");
				edgeOptions.addArguments("--start-maximized");
				edgeOptions.addArguments(
						"--user-agent=--user-agent=\"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36\"");
				edgeOptions.addArguments("--proxy-server=http://restrictedproxy.connect.te.com:80");
				// Ensure executable permission
				driverFileForLocal.setExecutable(true);
				EdgeDriverService service = new EdgeDriverService.Builder().usingDriverExecutable(driverFileForLocal)
						.usingAnyFreePort().build();
				// Launch Edge Browser
				WebDriver driver = new EdgeDriver(service, edgeOptions);
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));
				setWait(wait);
				setDriver(driver);
				driver.get("https://te-connectivity-uat1.planisware.live");
				driver.manage().window().maximize();
				Thread.sleep(50000);
				WebElement username = driver.findElement(By.xpath("//input[@name='loginfmt']"));
				username.sendKeys(prop.getProperty("Username"));
				System.out.println("Entered the Username");
				Thread.sleep(1000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement next = driver.findElement(By.xpath("//input[@type='submit']"));
				next.click();
				Thread.sleep(5000);
				System.out.println(driver.findElement(By.xpath("//input[@id='passwordInput']")).getText());
				WebElement password = driver.findElement(By.xpath("//input[@id='passwordInput']"));
				password.sendKeys(prop.getProperty("Password"));
				System.out.println("Entered the Password");
				Thread.sleep(1000);
				System.out.println(driver.findElement(By.xpath("(//span[@id='submitButton'])[1]")).getText());
				WebElement signIn = driver.findElement(By.xpath("//span[text()='Sign in']"));
				signIn.click();
				System.out.println("Clicked on SignIn button");
				Thread.sleep(2000);
				System.out.println(driver.findElement(By.xpath("//input[@type='submit']")).getText());
				WebElement yesButton = driver.findElement(By.xpath("//input[@type='submit']"));
				yesButton.click();
				Thread.sleep(5000);
			}
		} catch (Exception e) {
			e.printStackTrace();
		}
	}
	public static void pressTab() throws AWTException {
		Robot robot = new Robot();
		robot.keyPress(KeyEvent.VK_TAB);
		robot.keyRelease(KeyEvent.VK_TAB);
	}
	public static void pressEnter() throws AWTException {
		Robot robot = new Robot();
		robot.keyPress(KeyEvent.VK_ENTER);
		robot.keyRelease(KeyEvent.VK_ENTER);
	}
	public static void ctrlV(String stringToPaste) throws AWTException {
		Robot robot = new Robot();
		StringSelection strToPaste = new StringSelection(stringToPaste);
		Toolkit.getDefaultToolkit().getSystemClipboard().setContents(strToPaste, null);
		robot.keyPress(KeyEvent.VK_CONTROL);
		robot.keyPress(KeyEvent.VK_V);
		robot.keyRelease(KeyEvent.VK_V);
		robot.keyRelease(KeyEvent.VK_CONTROL);
	}
	public void tearDown(ITestResult result) {
		extent.flush();
		WebDriver driver = getDriver();
		if (driver != null) {
			driver.quit();
			removeDriver();
		}
	}
	public static String capturescreenshot() throws IOException {
		WebDriver driver = getDriver();
		File sourceFile = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
		File dest = new File("target/ScreensShots" + System.currentTimeMillis() + ".jpeg");
		String absolutePath = dest.getAbsolutePath();
		FileUtils.copyFile(sourceFile, dest);
		return absolutePath;
	}
	public static ThreadLocal<WebDriverWait> getWaitForWebDriver() {
		return waitForWebDriver;
	}
	public static void setWaitForWebDriver(ThreadLocal<WebDriverWait> waitForWebDriver) {
		planisware_setUpEnvironment.waitForWebDriver = waitForWebDriver;
	}
}