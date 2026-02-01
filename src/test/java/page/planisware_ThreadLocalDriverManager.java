package page;
import java.awt.AWTException;
import java.awt.Robot;
import java.awt.Toolkit;
import java.awt.datatransfer.StringSelection;
import java.awt.event.KeyEvent;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.util.Base64;
import java.util.HashMap;
import java.util.Map;
import java.util.Optional;
import java.util.Properties;
import org.openqa.selenium.By;
import org.openqa.selenium.NoSuchSessionException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.devtools.DevTools;
import org.openqa.selenium.devtools.v120.network.Network;
import org.openqa.selenium.devtools.v120.network.model.Headers;
import org.openqa.selenium.edge.EdgeDriver;
import org.openqa.selenium.edge.EdgeOptions;
import org.openqa.selenium.support.ui.WebDriverWait;
import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.reporter.ExtentSparkReporter;
public class planisware_ThreadLocalDriverManager {
	private static ThreadLocal<WebDriver> webDriver = new ThreadLocal<>();
	private static ThreadLocal<WebDriver> threadLocalDriver = new ThreadLocal<>();
	private static ThreadLocal<DevTools> threadLocalDevTools = new ThreadLocal<>();
	protected static final String USERNAME = "us0s0121@te.com";
	protected static final String PASSWORD = "IDB2OData";
	protected static final String PLANISWAREUSERNAME = "shalini.balakrishnan@te.com";
	protected static final String PLANISWARETEID = "TE583383";
	protected static final String PLANISWAREPASSWORD = "RNtfs@7843";
	private static final String extension = ".xlsx";
	public static final Path testData = Paths.get("src/test/resources/PLANISWARE_testdata" + extension);
	public static final String EXCEL_FILE_LOCATION = testData.toString();
	// blic static ExtentReports extent = ExtentReportManager.getInstance();
	public static ExtentSparkReporter spark = new ExtentSparkReporter("target/Spark.html");
	public static ExtentTest test;
	private static WebDriverWait waitForWebDriver;
	protected static Properties prop = new Properties();
	public static WebDriver getDriver() throws InterruptedException, IOException {
		if (threadLocalDriver.get() == null) {
			System.setProperty("webdriver.edge.driver", System.getProperty("user.dir") + "\\drivers\\msedgedriver.exe");
			// Edge Options
			EdgeOptions edgeOptions = new EdgeOptions();
			edgeOptions.addArguments("--headless");
			edgeOptions.addArguments("--start-maximized");
			edgeOptions.addArguments("--remote-allow-origins=*");
			// Launch Edge Browser
			WebDriver driver = new EdgeDriver(edgeOptions);
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));
			driver.get("https://te-connectivity-test.planisware.live/app/plw/home");
			Thread.sleep(5000);
			System.out.println("PDMLINK Page Title " + driver.getTitle());
			// System.out.println("User Details " +
			// driver.findElement(By.xpath("//span[@id='globalUser']")).getText());
		}
		return threadLocalDriver.get();
	}
	private static void setupDevTools(DevTools devTools) {
		// You can add any additional setup for DevTools here
		// For example, enable network domain
		devTools.send(Network.enable(Optional.<Integer>empty(), Optional.<Integer>empty(), Optional.<Integer>empty()));
		String auth = USERNAME + ":" + PASSWORD;
		String encodeToString = Base64.getEncoder().encodeToString(auth.getBytes());
		Map<String, Object> headers = new HashMap<>();
		headers.put("Authorization", "Basic " + encodeToString);
		devTools.send(Network.setExtraHTTPHeaders(new Headers(headers)));
		// Add more DevTools setup as needed
	}
	public static DevTools getDevTools() {
		return threadLocalDevTools.get();
	}
	public static void quitDriver() {
		if (threadLocalDriver.get() != null) {
			try {
				threadLocalDriver.get().quit();
			} catch (NoSuchSessionException e) {
				System.out.println("Session was already closed: " + e.getMessage());
			}
		}
	}
	public static WebDriverWait setConstants(WebDriver driver) throws IOException {
		waitForWebDriver = new WebDriverWait(driver, Duration.ofSeconds(60));
		// FileInputStream ip = new FileInputStream(System.getProperty("user.dir")+
		// "//src//test//java//com//tycoelectronics//pdmlink//pages//config.properties");
		// prop.load(ip);
		return waitForWebDriver;
	}
	public static Properties setProperties() throws IOException {
		FileInputStream ip = new FileInputStream(
				System.getProperty("user.dir") + "//src//test//resources//Config.properties");
		prop.load(ip);
		return prop;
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
	public static WebDriver getDriver1(String SharepointURL) throws InterruptedException, IOException, AWTException {
		if (threadLocalDriver.get() != null) {
			// WebDriver driver=new ChromeDriver();
			ChromeOptions options = new ChromeOptions();
			// options.addArguments("--headless");
			options.addArguments("incognito");
			options.addArguments("--start-maximized");
			options.addArguments("--remote-allow-origins=*");
			// Create ChromeDriver
			WebDriver driver = new ChromeDriver(options);
			threadLocalDriver.set(driver);
			// threadLocalDriver.set(ThreadGuard.protect(driver));
			waitForWebDriver = new WebDriverWait(driver, Duration.ofMinutes(1));
			FileInputStream ip = new FileInputStream(
					System.getProperty("user.dir") + "//src//test//resources//Config.properties");
			prop.load(ip);
			driver.get(SharepointURL);
			System.out.println(SharepointURL);
			Thread.sleep(5000);
			driver.findElement(By.xpath("//INPUT[@type='email']")).sendKeys(USERNAME);
			Thread.sleep(3000);
			driver.findElement(By.xpath("//INPUT[@data-report-value='Submit']")).click();
			Thread.sleep(5000);
			ctrlV(USERNAME);
			pressTab();
			Thread.sleep(2000);
			ctrlV(PASSWORD);
			pressEnter();
			Thread.sleep(5000);
			System.out.println(driver.getTitle());
			Thread.sleep(2000);
		}
		return threadLocalDriver.get();
	}
	public static WebDriver getDriver2() throws InterruptedException, IOException, AWTException {
		try {
			System.setProperty("webdriver.chrome.driver",
					System.getProperty("user.dir") + "\\drivers\\chromedriver.exe");
			ChromeOptions chromeOptions = new ChromeOptions();
//		          //chromeOptions.addArguments("incognito");
//		            chromeOptions.addArguments("--start-maximized");
//		            chromeOptions.addArguments("--remote-allow-origins=*");
			chromeOptions.addArguments("disable-extensions"); // Disable extensions
			chromeOptions.addArguments("disable-popup-blocking");
			WebDriver driver = new ChromeDriver(chromeOptions);
//		            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(60));		            
//		            Properties prop=new Properties();		        
//		            setDriver(driver);
			driver.get("https://te-connectivity-test.planisware.live/app");
			driver.manage().window().maximize();
			Thread.sleep(5000);
			driver.findElement(By.xpath("//INPUT[@type='email']")).sendKeys(PLANISWAREUSERNAME);
			Thread.sleep(3000);
			driver.findElement(By.xpath("//INPUT[@data-report-value='Submit']")).click();
			Thread.sleep(5000);
			ctrlV(PLANISWARETEID);
			pressTab();
			Thread.sleep(2000);
			ctrlV(PLANISWAREPASSWORD);
			pressEnter();
			Thread.sleep(5000);
			System.out.println(driver.getTitle());
			Thread.sleep(9000);
		} catch (Exception e) {
			e.printStackTrace();
		}
		return threadLocalDriver.get();
	}
	public static WebDriver getDriver3() throws InterruptedException, IOException, AWTException {
		try {
			System.setProperty("webdriver.edge.driver", System.getProperty("user.dir") + "\\drivers\\msedgedriver.exe");
			// Create Edge options (optional for custom configurations)
			EdgeOptions options = new EdgeOptions();
			options.addArguments("start-maximized"); // Open browser in maximized mode
			options.addArguments("disable-extensions"); // Disable extensions
			options.addArguments("disable-popup-blocking"); // Disable pop-up blocking
			WebDriver driver = new EdgeDriver(options);
			// Launch the Edge browser
			threadLocalDriver.set(driver);
//         // Step 1: Specify the folder path where the file is stored
//            String folderPath =System.getProperty("user.dir")+ "//src//test//resources//plainsware";
//            
//            // Step 2: Create a File object for the folder
//            File folder = new File(folderPath);
//
//            // Step 3: Validate the folder exists and is a directory
//            if (!folder.exists() || !folder.isDirectory()) {
//                System.out.println("Invalid folder path: " + folderPath);
//                return driver;
//            }
//
//            // Step 4: Retrieve the file name from the folder
//            String fileName = null;
//            File[] files = folder.listFiles();
//
//            if (files != null && files.length > 0) {
//            	for (int i = 0; i < files.length; i++) {
//                    File file = files[i];
//                //for (File file : files) {
//                    if (file.isFile()) {
//                        fileName = file.getName(); // Get the first file name
//                        break;
//                    }
//                    
//                }
//            }
//
//            if (fileName == null) {
//                System.out.println("No files found in the specified folder!");
//                return driver;
//            }
//          String fileName1= fileName;
//
//          String fileNameUpdated=null;
//         // Step 5: Remove the .xlsm extension from the file name
//            if (fileName1.endsWith(".xlsm")) {
//                fileNameUpdated = fileName1.substring(0, fileName.lastIndexOf(".xlsm"));
//            } 
		} catch (Exception e) {
			e.printStackTrace();
		}
		return threadLocalDriver.get();
	}
	public static WebDriver planIsware() throws InterruptedException, IOException, AWTException {
		WebDriver driver = null; // Initialize WebDriver here
		try {
			// Correct WebDriver property for Edge browser
			System.setProperty("webdriver.edge.driver", System.getProperty("user.dir") + "\\drivers\\msedgedriver.exe");
			// Create Edge options (optional for custom configurations)
			EdgeOptions options = new EdgeOptions();
			options.addArguments("disable-extensions"); // Disable extensions
			options.addArguments("disable-popup-blocking"); // Disable pop-up blocking
			// Initialize WebDriver for Edge
			if (driver == null) { // Ensure the driver is initialized only once
				driver = new EdgeDriver(options);
			}
			// Step 1: Specify the folder path where the file is stored
			String folderPath = System.getProperty("user.dir") + "//src//test//resources//plainsware";
			// Step 2: Create a File object for the folder
			File folder = new File(folderPath);
			// Step 3: Validate the folder exists and is a directory
			if (!folder.exists() || !folder.isDirectory()) {
				System.out.println("Invalid folder path: " + folderPath);
				return driver; // Return the driver even if it wasn't initialized properly
			}
			// Step 4: Retrieve the file name from the folder
			String fileName = null;
			File[] files = folder.listFiles();
			if (files != null && files.length > 0) {
				for (File file : files) {
					if (file.isFile()) {
						fileName = file.getName(); // Get the first file name
						break;
					}
				}
			}
			if (fileName == null) {
				System.out.println("No files found in the specified folder!");
				return driver; // Return the driver if no file is found
			}
			// Step 5: Create the dynamic URL using the file name
			String baseUrl = "https://te-connectivity-test.planisware.live/app/plw/projects/" + fileName
					+ "/Activetab%20workbooks/P&L";
			System.out.println("Dynamic URL: " + baseUrl);
			// Step 6: Navigate to the dynamic URL
			driver.get(baseUrl);
			// Print the page title to verify navigation
			System.out.println("Page Title: " + driver.getTitle());
			// Step 7: Maximize the window
			driver.manage().window().maximize();
		} catch (Exception e) {
			e.printStackTrace();
		}
		return driver; // Return the initialized driver
	}
	public static WebDriver getDriver4() {
		// TODO Auto-generated method stub
		return null;
	}
}