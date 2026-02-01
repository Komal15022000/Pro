package Helpers;


import org.apache.commons.io.FileUtils;
import org.apache.logging.log4j.LogManager;
import org.apache.logging.log4j.Logger;
import org.openqa.selenium.*;

import com.aventstack.extentreports.ExtentReports;
import com.aventstack.extentreports.ExtentTest;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.awt.image.RasterFormatException;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.text.SimpleDateFormat;
import java.util.*;

public class ExtentUtility {
    final static Logger LOGGER = LogManager.getLogger(ExtentUtility.class);
    public static ExtentTest test;
    public static ExtentReports extent;
    public static String reportFolder = "";
    private static Map a = new HashMap();
    public static WebDriver driver;
//
    public ExtentUtility() {
    }

  
    public static synchronized ExtentTest getTest() {
        return (ExtentTest)a.get((int)Thread.currentThread().getId());
    }

     
    public static String takeScreenShotForExtentReport() {
        Calendar cal = Calendar.getInstance();
        long s = cal.getTimeInMillis();

        File screen = null;
        try {
            String imgQuality = ExtentUtility.getPropertyValue("imageQuality");

            if (LOGGER.isDebugEnabled()) {
                LOGGER.debug("Img Quality" + imgQuality);
            }

            screen = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);

            if (imgQuality.equalsIgnoreCase("low")) {
                String filePath = "ReportGenerator/" + ExtentUtility.reportFolder + "/Screenshots/image" + s + ".png";
                FileUtils.copyFile(screen, new File(filePath));
                File file = new File(filePath);
                if (file.delete()) {
                } else if (LOGGER.isDebugEnabled()) {
                    LOGGER.debug(filePath + " does not exist");
                }
            } else if (imgQuality.equalsIgnoreCase("high")) {
                String newfilePath1 = "ReportGenerator/" + ExtentUtility.reportFolder + "/Screenshots/img" + s + ".png";
                FileUtils.copyFile(screen, new File(newfilePath1));
            }

        } catch (
                Exception e) {
            LOGGER.info(e);
        }
        return ("Screenshots/img" + s + ".png");
    }

    public static  String takeScreenShotcomponentsForExtentReport(String xpath) {
        Calendar cal = Calendar.getInstance();
        long s = cal.getTimeInMillis();
        WebElement ele = driver.findElement(By.xpath(xpath));
        File screen = null;
        try {
            String imgQuality = ExtentUtility.getPropertyValue("imageQuality");

            if (LOGGER.isDebugEnabled()) {
                LOGGER.debug("Img Quality" + imgQuality);
            }

            screen = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
            BufferedImage fullImg = ImageIO.read(screen);

// Get the location of element on the page
            Point point = ele.getLocation();

// Get width and height of the element
            int eleWidth = ele.getSize().getWidth();
            int eleHeight = ele.getSize().getHeight();

// Crop the entire page screenshot to get only element screenshot
            try {
                BufferedImage eleScreenshot = fullImg.getSubimage(point.getX(), point.getY(),
                        point.getX()+eleWidth, point.getY()+eleHeight);
                ImageIO.write(eleScreenshot, "png", screen);
            }catch (RasterFormatException ignoRasterFormatException)
            {

            }


                String newfilePath1 = "ReportGenerator/" + ExtentUtility.reportFolder + "/Screenshots/img" + s + ".png";
                FileUtils.copyFile(screen, new File(newfilePath1));


        } catch (
                Exception e) {
            LOGGER.info(e);
        }
        return ("Screenshots/img" + s + ".png");
    }
    public static String getPropertyValue(String key) throws IOException {
        String value = "";
        try {

            InputStream fileInputStream = Files.newInputStream(Paths.get("data.properties"));

            Properties property = new Properties();
            property.load(fileInputStream);

            value = property.getProperty(key);

            fileInputStream.close();

        } catch (Exception e) {
            e.printStackTrace();
        }
        return value;

    }
}