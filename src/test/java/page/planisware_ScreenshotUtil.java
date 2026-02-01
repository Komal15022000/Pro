package page;
import java.io.File;
import java.io.IOException;
import java.text.SimpleDateFormat;
import java.util.Date;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.io.FileHandler;
public class planisware_ScreenshotUtil {
	public static void takeScreenshot(WebDriver driver, String testName, String status) {
		// Create a timestamp string for uniqueness
		String timestamp = new SimpleDateFormat("yyyyMMdd_HHmmss").format(new Date());
		// Create file name
		String fileName = testName + "_" + status + "_" + timestamp + ".png";
		String filePath = "screenshots/" + fileName;
		// Take screenshot
		File srcFile = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
		File destFile = new File(filePath);
		// Save the screenshot
		try {
			FileHandler.copy(srcFile, destFile);
			System.out.println("Screenshot saved: " + filePath);
		} catch (IOException e) {
			System.out.println("Failed to save screenshot: " + e.getMessage());
		}
	}
}