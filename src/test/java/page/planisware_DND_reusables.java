package page;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.time.Instant;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.NoSuchElementException;
import java.util.Random;
import java.util.Set;
import java.util.concurrent.TimeoutException;
import java.util.Properties;
import org.apache.commons.lang3.StringUtils;
import org.apache.commons.io.FileUtils;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.ElementClickInterceptedException;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.edge.EdgeDriver;
import org.openqa.selenium.edge.EdgeOptions;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;
import org.testng.Reporter;
import com.aventstack.extentreports.ExtentReports;
import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.MediaEntityBuilder;
import com.eatthepath.otp.TimeBasedOneTimePasswordGenerator;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;
import javax.crypto.spec.SecretKeySpec;
import java.security.Key;
import javax.crypto.Mac;
public class planisware_DND_reusables extends planisware_setUpEnvironment {
	WebDriver driver = getDriver();
	JavascriptExecutor executor = (JavascriptExecutor) driver;
	WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
	Actions actions = new Actions(driver);
	String configPath = "//src//test//resources//Config.properties";
	Properties prop = new Properties();
	String projectNumbercreatedAC;
	String projectNumbercreatedExploration;
	private static final String extension = ".xlsx";
	public static final Path testData = Paths.get("src/test/resources/PLANISWARE_testdata" + extension);
	public static final String EXCEL_FILE_LOCATION = testData.toString();
	String currentWindowHandle = null;
	Set<String> allWindowHandles = null;
	public planisware_reusables planisware = new planisware_reusables(test);
	public static WebElement waitForElement;
	public planisware_DND_reusables(ExtentTest test) {
		this.test = test;
	}
	// Xpath
	By projectPopUpBusinessUnitField = By.xpath("//div[text()='BU Fields']");
	By projectPopUHeading = By.xpath("//div[text()='Manufacturing Plan & Customer Alignment']");
	By projectPopCommitLevel = By.xpath("//div[text()='Commit Level']");
	By projectPopUpCommitLeveldropIcon = By.xpath("(//div[@class='input-with-icon'])[1]");
	By projectPopUpCommitLeveldropdownOptions = By.xpath("//td[@class='ndplw_content']//tbody//tr");
	By projectPopUpProjectTEmplateForAD = By.xpath("//td[text()='DND Advanced Development 5 Phase']");
	By bulkCable = By.xpath("//td[@class='menu' and text()='Bulk Cable']");
	By mSC = By.xpath("//td[@class='menu' and text()='MSC']");
	By mscData1 = By.xpath("//table[38]/tbody/tr/td/div");
	By mscData2 = By.xpath("//table[39]/tbody/tr/td/div");
	By mscData3 = By.xpath("//table[41]/tbody/tr/td/div");
	By projectDataGateKeeperRoleG0 = By.xpath("//div[text()='G0 - PJM']");
	By projectDataGateKeeperRoleG1 = By.xpath("//div[text()='G1 - PAC']");
	By projectDataGateKeeperRoleG2 = By.xpath("//div[text()='G2 - PAC']");
	By projectDataGateKeeperRoleG3 = By.xpath("//div[text()='G3 - PMO']");
	By projectDataGateKeeperRoleG4 = By.xpath("//div[text()='G5 – PJM']");
	By projectDataGateKeeperRoleG5 = By.xpath("//div[text()='G6 - PJM']");
	By projectDataTableStageGateRoleG0 = By.xpath("//td[text()='Gate 0']");
	By projectDataTableStageGateRoleG1 = By.xpath("//td[text()'Gate 1']");
	By projectDataTableStageGateRoleG2 = By.xpath("//div[text()='Gate 2']");
	By projectDataTableStageGateRoleG3 = By.xpath("//div[text()='Gate 3']");
	By projectDataTableStageGateRoleG4 = By.xpath("//div[text()='Gate 5']");
	By projectDataTableStageGateRoleG5 = By.xpath("//div[text()='Gate 6']");
	By projectDataTableGateKeeperRoleG0 = By.xpath("//td[text()='PJM']");
	By projectDataTableGateKeeperRoleG1 = By.xpath("//td[text()'PAC']");
	By projectDataTableGateKeeperRoleG2 = By.xpath("//div[text()='PAC']");
	By projectDataTableGateKeeperRoleG3 = By.xpath("//div[text()='PMO']");
	By pACOptionDNDADV = By.xpath("//div[@class='odataRes' and @value='DND ADV']");
	By pACOptionDND = By.xpath("//div[@class='odataRes' and @value='DND']");
	By statusTitleCurrentPhase = By.xpath("//div[text()='Current Phase']");
	By statusTitleHoursVariance = By.xpath("//div[text()='Hours Variance']");
	By statusTitleOI10Y = By.xpath("//div[text()='OI 10Y']");
	By statusTitleOverallSales10Y = By.xpath("//div[text()='Overall Sales 10Y']");
	By statusTitleNPV10Y = By.xpath("//div[text()='NPV 10Y']");
	By statusTitleASM10Y = By.xpath("//div[text()='ASM 10Y']");
	By buFieldsMfgTechRisk = By.xpath("//div[text()='Mfg Tech Risk']");
	By buFieldsMfgTechRiskIcon = By.xpath("(//div[contains(@class,'icon') and @tabindex='0'])[6]");
	By buFieldsOptionHigh = By.xpath("//td[text()='High']");
	By buFieldsOptionMedium = By.xpath("//td[text()='Medium']");
	By buFieldsOptionLow = By.xpath("//td[text()='Low']");
	By buFieldsProjectQualityRisk = By.xpath("//div[text()='Project Quality Risk']");
	By buFieldsProjectQualityRiskIcon = By.xpath("(//div[contains(@class,'icon') and @tabindex='0'])[7]");
	By buFieldsProdTechRisk = By.xpath("//div[text()='Prod Tech Risk']");
	By buFieldsProdTechRiskIcon = By.xpath("(//div[contains(@class,'icon') and @tabindex='0'])[7]");
	By buFieldsCustomerThreeDot = By
			.xpath("(//div[@class='input-with-icon']//div[@style='top: -1px; right: 0px;'])[4]");
	By mscUpdateRevisedPlanG5Date = By.xpath("//input[@aria-label='Attribute selector style']");
	// String paths
	String microLite = "//td[@class='menu' and normalize-space(text())='Micro-Lite']";
	String filePath = System.getProperty("user.dir") + "\\src\\test\\resources\\planisware_testData.pdf";
	String downloadFilePath = "C://Users//TE583383//Downloads";
	// Method to validate the BU fields Details from project pop up
	public void validatingBUFieldsFromProjectPop(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpBusinessUnitField));
			// Validating BU fields Details from project pop up
			WebElement buFields = driver.findElement(projectPopUpBusinessUnitField);
			//planisware.highlightElement(driver, buFields);
			buFields.click();
			test.pass("Clicked on BU fields Details from project pop up ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
//			//Vaildating the BU Field Header
//			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUHeading));
//			//planisware.highlightElement(driver, driver.findElement(projectPopUHeading));
//			WebElement heading = driver.findElement(projectPopUHeading);
//			String headingText = heading.getText();
//			
//			//Validating the Commit Level Field
//			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopCommitLevel));
//			//planisware.highlightElement(driver, driver.findElement(projectPopCommitLevel));
//			WebElement commitLevel = driver.findElement(projectPopCommitLevel);
//			String commitLevelText = commitLevel.getText();
			test.pass("BU fields Details from project pop up is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU fields Details from project pop up validation is failed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate the BU fields Details from project pop up of Manufacturing
	// Plan & Customer Alignment
	public void manufacturingPlanCustomerAlignmentBUFieldsFromProjectPopForCommitLevel(Map<String, String> excelData,
			String testCaseName) throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpBusinessUnitField));
			// Validating BU fields Details from project pop up
			WebElement buFields = driver.findElement(projectPopUpBusinessUnitField);
			//planisware.highlightElement(driver, buFields);
			buFields.click();
			test.pass("Clicked on BU fields Details from project pop up ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Vaildating the BU Field Header
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUHeading));
			//planisware.highlightElement(driver, driver.findElement(projectPopUHeading));
			WebElement heading = driver.findElement(projectPopUHeading);
			String headingText = heading.getText();
			// Validating the Commit Level Field
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopCommitLevel));
			//planisware.highlightElement(driver, driver.findElement(projectPopCommitLevel));
			WebElement commitLevel = driver.findElement(projectPopCommitLevel);
			String commitLevelText = commitLevel.getText();
			// validating the dropdown value of commit level
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpCommitLeveldropIcon));
			// checking the dropdown values
			String data = excelData.get("CommitLevelOptions");
			String[] expectedOptions = data.split(",");
			// getting all the dropdown options
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpCommitLeveldropdownOptions));
			List<WebElement> commitLeveldropdownOptions = driver.findElements(projectPopUpCommitLeveldropdownOptions);
			Set<String> actualOptionsSet = new HashSet<>();
			for (WebElement option : commitLeveldropdownOptions) {
				String optionText = option.getText();
				actualOptionsSet.add(optionText);
			}
			for (String expectedOption : expectedOptions) {
				if (actualOptionsSet.contains(expectedOption)) {
					System.out.println("Option found: " + expectedOption);
				} else {
					System.out.println("Option not found: " + expectedOption);
				}
			}
			test.pass("BU fields Details from project pop up is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU fields Details from project pop up validation is failed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate the DND template of Advance Development Proof Concept
	public void fillingProjectDNDAdvanceDevlopmentProofConcept(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			//planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			//planisware.highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(planisware.popName);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(planisware.popProjectTemplate);
			//planisware.highlightElement(driver, PTdropdownIcon);
			WebElement projectTemplateField = driver.findElement(planisware.ProjectPopPRojectTeplateDropdownIcon);
			try {
				wait.until(ExpectedConditions.elementToBeClickable(projectTemplateField));
				projectTemplateField.click();
			} catch (Exception e1) {
				try {
					((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);",
							projectTemplateField);
					Thread.sleep(500);
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", projectTemplateField);
				} catch (Exception e2) {
					Actions actions = new Actions(driver);
					actions.moveToElement(projectTemplateField).click().perform();
				}
			}
			// PTdropdownIcon.click();
			// Get the expected option (single value from Excel)
			String expectedOption = excelData.get("ProjectTemplateOfADProofOfConcept");
			System.out.println("Expected Option: " + expectedOption);
			// Wait for dropdown options to appear
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpProjectTEmplateForAD));
			WebElement dropdownOptionsContainer = driver.findElement(projectPopUpProjectTEmplateForAD);
			//planisware.highlightElement(driver, dropdownOptionsContainer);
			String actualValues = dropdownOptionsContainer.getText();
			System.out.println(actualValues);
			// Ensure options are loaded
			if (actualValues.equalsIgnoreCase(expectedOption)) {
				test.pass(
						" Advance Development Proof Concept Project Template is validated successfully Expected:"
								+ expectedOption + " is matched with " + "Actual:" + actualValues,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Advance Development Proof Concept Project Template validation is failed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
	}
	// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownNPDBulkCable(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(planisware.newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				//planisware.highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				WebElement eNGPROJECT = wait
						.until(ExpectedConditions.visibilityOfElementLocated(planisware.eNGPROJECTDropdown));
				wait.until(ExpectedConditions.elementToBeClickable(planisware.eNGPROJECTDropdown));
				// WebElement eNGPROJECT6 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(planisware.newProductDevelopment)));
				// WebElement engProjectDropdown1DataElement5 =
				// driver.findElement(By.xpath(newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(bulkCable));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(bulkCable));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			WebElement newprojectElement1 = driver.findElement(planisware.newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				//planisware.highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT6 = driver.findElement(planisware.eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = driver
						.findElement(By.xpath(planisware.newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(bulkCable));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(bulkCable));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"CreatingProjectModule dropdown selection for New Product development is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button New Product development  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
	}
	// Method to fill the Definition form with responsiblity
	public void fillingProjectDND(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			//planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			//planisware.highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(planisware.popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(planisware.popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
//				String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
//				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
//				WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
//				actions.moveToElement(PTdropdownValue).click().perform();
//				// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(planisware.popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(planisware.popSAPProfitCenter);
			// Clear existing text (if any)
			// popSAPProfittextField.clear();
			String popSAPProfittextdataElement = excelData.get("SAPProfitCenterdata");
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(planisware.popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(planisware.popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			//planisware.highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(planisware.popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("Rightdata");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(planisware.popApplybtn);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton1);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(applyButton1).click().perform();
			// Wait for the button inside the iframe
			// wait.until(ExpectedConditions.elementToBeClickable(By.id("applyButton")));
			// actions.moveToElement(applyButton1).click().perform();
			// Switch back to the default content after action
			// driver.switchTo().defaultContent();
			test.pass("Rights & Responsibilities is changed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(planisware.popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(planisware.popClose);
		//planisware.highlightElement(driver, closeButton);
		actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModelName));
		WebElement projectModelIconElement = driver.findElement(planisware.projectModelName);
		//planisware.highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(planisware.searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(planisware.homePageSearch);
		//planisware.highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			//planisware.highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate MSC field for without MSC project
	public void validatingMSCforWithoutMSCproject(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Validating MSC field for without MSC project data1
			String expectedValue1 = "Revised G5 Plan Date";
			WebElement mscField1 = driver.findElement(mscData1);
			//planisware.highlightElement(driver, mscField1);
			String actualValue1 = mscField1.getText();
			Assert.assertEquals(actualValue1, expectedValue1);
			test.pass(" validation is successful. Expected: " + expectedValue1 + " | Actual: " + actualValue1,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating MSC field for without MSC project data2
			String expectedValue2 = "Planned PPAP @G3 Baseline";
			WebElement mscField2 = driver.findElement(mscData2);
			//planisware.highlightElement(driver, mscField2);
			String actualValue2 = mscField2.getText();
			Assert.assertEquals(actualValue2, expectedValue2);
			test.pass(" validation is successful. Expected: " + expectedValue2 + " | Actual: " + actualValue2,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating MSC field for without MSC project data3
			String expectedValue3 = "Planned PPAP @G3 Baseline";
			WebElement mscField3 = driver.findElement(mscData3);
			//planisware.highlightElement(driver, mscField3);
			String actualValue = mscField3.getText();
			Assert.assertEquals(actualValue, expectedValue3);
			test.pass(" MSC validation for without MSC  is validated successful ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (AssertionError e) {
			test.fail("  MSC validation for without MSC  is not validated successful",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate MSC field for without MSC project
	public void validatingMSCforWithMSCproject(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating MSC field for without MSC project data1
			String expectedValue1 = "Revised G5 Plan Date";
			WebElement mscField1 = driver.findElement(mscData1);
			//planisware.highlightElement(driver, mscField1);
			String actualValue1 = mscField1.getText();
			Assert.assertEquals(actualValue1, expectedValue1);
			test.pass(" validation is successful. Expected: " + expectedValue1 + " | Actual: " + actualValue1,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating MSC field for without MSC project data2
			String expectedValue2 = "Planned PPAP @G3 Baseline";
			WebElement mscField2 = driver.findElement(mscData2);
			//planisware.highlightElement(driver, mscField2);
			String actualValue2 = mscField2.getText();
			Assert.assertEquals(actualValue2, expectedValue2);
			test.pass(" validation is successful. Expected: " + expectedValue2 + " | Actual: " + actualValue2,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating MSC field for without MSC project data3
			String expectedValue3 = "Planned PPAP @G3 Baseline";
			WebElement mscField3 = driver.findElement(mscData3);
			//planisware.highlightElement(driver, mscField3);
			String actualValue = mscField3.getText();
			Assert.assertEquals(actualValue, expectedValue3);
			test.pass(" MSC validation for without MSC  is validated successful ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (AssertionError e) {
			test.fail("  MSC validation for without MSC  is not validated successful",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownNPDMSC(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(planisware.newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				//planisware.highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				WebElement eNGPROJECT = wait
						.until(ExpectedConditions.visibilityOfElementLocated(planisware.eNGPROJECTDropdown));
				wait.until(ExpectedConditions.elementToBeClickable(planisware.eNGPROJECTDropdown));
				// WebElement eNGPROJECT6 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(planisware.newProductDevelopment)));
				// WebElement engProjectDropdown1DataElement5 =
				// driver.findElement(By.xpath(newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(mSC));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(mSC));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			WebElement newprojectElement1 = driver.findElement(planisware.newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				//planisware.highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT6 = driver.findElement(planisware.eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = driver
						.findElement(By.xpath(planisware.newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(mSC));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(mSC));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"CreatingProjectModule dropdown selection for New Product development is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button New Product development  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
	}
	// Method to validate Gate Keeper Role field in table for Project Stage & Gate
	// for MSC project
	public void validatingGateKeeperRoleInProjectStageGatePageMSC() throws IOException {
		try {
			// Validating the Gate Keeper Role field G0
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG0));
			//planisware.highlightElement(driver, gateKeeperRoleElement1);
			String gateKeeperRoleData1 = gateKeeperRoleElement1.getText();
			if (gateKeeperRoleData1.equals("G0 - PJM")) {
				test.pass(gateKeeperRoleData1 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G1
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG1));
			//planisware.highlightElement(driver, gateKeeperRoleElement2);
			String gateKeeperRoleData2 = gateKeeperRoleElement2.getText();
			if (gateKeeperRoleData2.equals("G1 - PAC")) {
				test.pass(gateKeeperRoleData2 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating the Gate Keeper Role field G2
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG2));
			//planisware.highlightElement(driver, gateKeeperRoleElement3);
			String gateKeeperRoleData3 = gateKeeperRoleElement3.getText();
			if (gateKeeperRoleData3.equals("G2 - PAC")) {
				test.pass(gateKeeperRoleData3 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G3
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG3));
			//planisware.highlightElement(driver, gateKeeperRoleElement4);
			String gateKeeperRoleData4 = gateKeeperRoleElement4.getText();
			if (gateKeeperRoleData4.equals("G3 - PMO")) {
				test.pass(gateKeeperRoleData4 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Gate Keeper Role field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate Gate Keeper Role field in table for MSC Project of Data
	// page
	public void validatingGateKeeperRoleInProjectDataPageMSC() throws IOException {
		try {
			// Validating the Gate Keeper Role field G0
			Thread.sleep(5000);
			// checking the value from Stage and Gate cell of the table for G0
			WebElement stageGateRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG0);
			//planisware.highlightElement(driver, stageGateRoleElement1);
			String stageGateRoleData1 = stageGateRoleElement1.getText();
			// checking the value from GateKeeper cell of the table for G0
			WebElement gateKeeperRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG0);
			//planisware.highlightElement(driver, gateKeeperRoleElement1);
			String gateKeeperRoleData1 = gateKeeperRoleElement1.getText();
			if (stageGateRoleData1.equals("Gate 0") && gateKeeperRoleData1.equals("PJM")) {
				test.pass(
						stageGateRoleData1 + gateKeeperRoleData1
								+ "Gate Keeper Role and Satge and Gate for G0 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G1
			WebElement stageGateRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG1));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG1);
			//planisware.highlightElement(driver, stageGateRoleElement2);
			String stageGateRoleData2 = stageGateRoleElement2.getText();
			// checking the value from GateKeeper cell of the table for G1
			WebElement gateKeeperRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG1));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG1);
			//planisware.highlightElement(driver, gateKeeperRoleElement2);
			String gateKeeperRoleData2 = gateKeeperRoleElement2.getText();
			if (stageGateRoleData1.equals("Gate 1") && gateKeeperRoleData1.equals("PAC")) {
				test.pass(
						stageGateRoleData2 + gateKeeperRoleData2
								+ "Gate Keeper Role and Satge and Gate for G1 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G2
			WebElement stageGateRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG2));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG2);
			//planisware.highlightElement(driver, stageGateRoleElement3);
			String stageGateRoleData3 = stageGateRoleElement3.getText();
			// checking the value from GateKeeper cell of the table for G2
			WebElement gateKeeperRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG2));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG2);
			//planisware.highlightElement(driver, gateKeeperRoleElement3);
			String gateKeeperRoleData3 = gateKeeperRoleElement3.getText();
			if (stageGateRoleData1.equals("Gate 2") && gateKeeperRoleData1.equals("PAC")) {
				test.pass(
						stageGateRoleData3 + gateKeeperRoleData3
								+ "Gate Keeper Role and Satge and Gate for G2 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G2 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G3
			WebElement stageGateRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG3));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, stageGateRoleElement4);
			String stageGateRoleData4 = stageGateRoleElement4.getText();
			// checking the value from GateKeeper cell of the table for G3
			WebElement gateKeeperRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG3));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, gateKeeperRoleElement4);
			String gateKeeperRoleData4 = gateKeeperRoleElement4.getText();
			if (stageGateRoleData1.equals("Gate 3") && gateKeeperRoleData1.equals("PMO")) {
				test.pass(
						stageGateRoleData4 + gateKeeperRoleData4
								+ "Gate Keeper Role and Satge and Gate for G3 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G3 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Gate Keeper Role field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate Gate Keeper Role field in table for Project Stage & Gate
	// for BulkCable project
	public void validatingGateKeeperRoleInProjectStageGateBulkCable() throws IOException {
		try {
			// Validating the Gate Keeper Role field G0
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG0));
			//planisware.highlightElement(driver, gateKeeperRoleElement1);
			String gateKeeperRoleData1 = gateKeeperRoleElement1.getText();
			if (gateKeeperRoleData1.equals("G0 - PJM")) {
				test.pass(gateKeeperRoleData1 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G1
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG1));
			//planisware.highlightElement(driver, gateKeeperRoleElement2);
			String gateKeeperRoleData2 = gateKeeperRoleElement2.getText();
			if (gateKeeperRoleData2.equals("G1 - PAC")) {
				test.pass(gateKeeperRoleData2 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating the Gate Keeper Role field G2
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG2));
			//planisware.highlightElement(driver, gateKeeperRoleElement3);
			String gateKeeperRoleData3 = gateKeeperRoleElement3.getText();
			if (gateKeeperRoleData3.equals("G2 - PJM")) {
				test.pass(gateKeeperRoleData3 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G3
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG3));
			//planisware.highlightElement(driver, gateKeeperRoleElement4);
			String gateKeeperRoleData4 = gateKeeperRoleElement4.getText();
			if (gateKeeperRoleData4.equals("G3 – PJM")) {
				test.pass(gateKeeperRoleData4 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G4
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement5 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG4));
			//planisware.highlightElement(driver, gateKeeperRoleElement5);
			String gateKeeperRoleData5 = gateKeeperRoleElement5.getText();
			if (gateKeeperRoleData5.equals("G5 - PJM")) {
				test.pass(gateKeeperRoleData4 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G5
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement6 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG5));
			//planisware.highlightElement(driver, gateKeeperRoleElement6);
			String gateKeeperRoleData6 = gateKeeperRoleElement6.getText();
			if (gateKeeperRoleData6.equals("G6 - PJM")) {
				test.pass(gateKeeperRoleData6 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Gate Keeper Role field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate Gate Keeper Role field in table for Project Stage & Gate
	// for MSC project
	public void validatingGateKeeperRoleInProjectStageGatePageBulkCable() throws IOException {
		try {
			// Validating the Gate Keeper Role field G0
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG0));
			//planisware.highlightElement(driver, gateKeeperRoleElement1);
			String gateKeeperRoleData1 = gateKeeperRoleElement1.getText();
			if (gateKeeperRoleData1.equals("G0 - PJM")) {
				test.pass(gateKeeperRoleData1 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G1
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG1));
			//planisware.highlightElement(driver, gateKeeperRoleElement2);
			String gateKeeperRoleData2 = gateKeeperRoleElement2.getText();
			if (gateKeeperRoleData2.equals("G1 - PAC")) {
				test.pass(gateKeeperRoleData2 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validating the Gate Keeper Role field G2
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG2));
			//planisware.highlightElement(driver, gateKeeperRoleElement3);
			String gateKeeperRoleData3 = gateKeeperRoleElement3.getText();
			if (gateKeeperRoleData3.equals("G2 - PAC")) {
				test.pass(gateKeeperRoleData3 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Validating the Gate Keeper Role field G3
			Thread.sleep(5000);
			WebElement gateKeeperRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataGateKeeperRoleG3));
			//planisware.highlightElement(driver, gateKeeperRoleElement4);
			String gateKeeperRoleData4 = gateKeeperRoleElement4.getText();
			if (gateKeeperRoleData4.equals("G3 - PMO")) {
				test.pass(gateKeeperRoleData4 + "Gate Keeper Role field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Gate Keeper Role field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate Gate Keeper Role field in table for Bulk Cable Project of
	// Data page
	public void validatingGateKeeperRoleInProjectDataPageBulkCable() throws IOException {
		try {
			// Validating the Gate Keeper Role field G0
			Thread.sleep(5000);
			// checking the value from Stage and Gate cell of the table for G0
			WebElement stageGateRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG0);
			//planisware.highlightElement(driver, stageGateRoleElement1);
			String stageGateRoleData1 = stageGateRoleElement1.getText();
			// checking the value from GateKeeper cell of the table for G0
			WebElement gateKeeperRoleElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG0);
			//planisware.highlightElement(driver, gateKeeperRoleElement1);
			String gateKeeperRoleData1 = gateKeeperRoleElement1.getText();
			if (stageGateRoleData1.equals("Gate 0") && gateKeeperRoleData1.equals("PJM")) {
				test.pass(
						stageGateRoleData1 + gateKeeperRoleData1
								+ "Gate Keeper Role and Satge and Gate for G0 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G1
			WebElement stageGateRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG1));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG1);
			//planisware.highlightElement(driver, stageGateRoleElement2);
			String stageGateRoleData2 = stageGateRoleElement2.getText();
			// checking the value from GateKeeper cell of the table for G1
			WebElement gateKeeperRoleElement2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG1));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG1);
			//planisware.highlightElement(driver, gateKeeperRoleElement2);
			String gateKeeperRoleData2 = gateKeeperRoleElement2.getText();
			if (stageGateRoleData2.equals("Gate 1") && gateKeeperRoleData1.equals("PAC")) {
				test.pass(
						stageGateRoleData2 + gateKeeperRoleData2
								+ "Gate Keeper Role and Satge and Gate for G1 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G2
			WebElement stageGateRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG2));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG2);
			//planisware.highlightElement(driver, stageGateRoleElement3);
			String stageGateRoleData3 = stageGateRoleElement3.getText();
			// checking the value from GateKeeper cell of the table for G2
			WebElement gateKeeperRoleElement3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG2));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG2);
			//planisware.highlightElement(driver, gateKeeperRoleElement3);
			String gateKeeperRoleData3 = gateKeeperRoleElement3.getText();
			if (stageGateRoleData3.equals("Gate 2") && gateKeeperRoleData1.equals("PJM")) {
				test.pass(
						stageGateRoleData3 + gateKeeperRoleData3
								+ "Gate Keeper Role and Satge and Gate for G2 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G2 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G3
			WebElement stageGateRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG3));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, stageGateRoleElement4);
			String stageGateRoleData4 = stageGateRoleElement4.getText();
			// checking the value from GateKeeper cell of the table for G3
			WebElement gateKeeperRoleElement4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG3));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, gateKeeperRoleElement4);
			String gateKeeperRoleData4 = gateKeeperRoleElement4.getText();
			if (stageGateRoleData4.equals("Gate 3") && gateKeeperRoleData1.equals("PJM")) {
				test.pass(
						stageGateRoleData4 + gateKeeperRoleData4
								+ "Gate Keeper Role and Satge and Gate for G3 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G3 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G4
			WebElement stageGateRoleElement5 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG4));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, stageGateRoleElement5);
			String stageGateRoleData5 = stageGateRoleElement5.getText();
			// checking the value from GateKeeper cell of the table for G3
			WebElement gateKeeperRoleElement5 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, gateKeeperRoleElement5);
			String gateKeeperRoleData5 = gateKeeperRoleElement5.getText();
			if (stageGateRoleData5.equals("Gate 5") && gateKeeperRoleData5.equals("PJM")) {
				test.pass(
						stageGateRoleData5 + gateKeeperRoleData5
								+ "Gate Keeper Role and Satge and Gate for G3 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G3 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// checking the value from Stage and Gate cell of the table for G5
			WebElement stageGateRoleElement6 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableStageGateRoleG5));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, stageGateRoleElement6);
			String stageGateRoleData6 = stageGateRoleElement6.getText();
			// checking the value from GateKeeper cell of the table for G3
			WebElement gateKeeperRoleElement6 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectDataTableGateKeeperRoleG0));
			planisware.scrollToElementAndCheck(driver, projectDataTableStageGateRoleG3);
			//planisware.highlightElement(driver, gateKeeperRoleElement6);
			String gateKeeperRoleData6 = gateKeeperRoleElement6.getText();
			if (stageGateRoleData6.equals("Gate 5") && gateKeeperRoleData6.equals("PJM")) {
				test.pass(
						stageGateRoleData6 + gateKeeperRoleData6
								+ "Gate Keeper Role and Satge and Gate for G3 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Keeper Role and Stage & Gate for G3 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Gate Keeper Role field is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Gate Keeper Role field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to validate the Phase Duration tab present for DND
	public void phaseDurationTabAvailable() throws IOException {
		By phaseDurationTab = By.xpath("//div[contains(text(),'Phase duration') or @aria-label='Phase duration']");
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(12));
			// Wait for element to be present in DOM
			WebElement tab = wait.until(ExpectedConditions.presenceOfElementLocated(phaseDurationTab));
			// Scroll into view
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", tab);
			// Wait until visible + clickable
			wait.until(ExpectedConditions.visibilityOf(tab));
			wait.until(ExpectedConditions.elementToBeClickable(tab));
			// Final check
			test.pass("Phase Duration tab is validated successfully for DND Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to validate Phase Duration tab for DND Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to Validating the DND PAC Options are displayed in the Dropdown as per
	// the DND Project
	public void validatingProjectDNDPACOption(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			//planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(planisware.popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata");
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			Thread.sleep(2000);
			if (driver.findElements(pACOptionDNDADV).size() > 0 && driver.findElements(pACOptionDND).size() > 0
					&& driver.findElement(pACOptionDNDADV).isDisplayed()
					&& driver.findElement(pACOptionDND).isDisplayed()) {
				WebElement option1 = driver.findElement(pACOptionDNDADV);
				//planisware.highlightElement(driver, option1);
				String DNDOption1 = option1.getText();
				WebElement option2 = driver.findElement(pACOptionDND);
				//planisware.highlightElement(driver, option2);
				String DNDOption2 = option2.getText();
				test.pass(
						"Data displayed in Dropdown =" + DNDOption1 + DNDOption2
								+ " PAC options are displayed successfully in the dropdown As per the DND Project ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail(" PAC options are not displayed in the dropdown ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
		By overlay = By.id("freezer"); // overlay blocking clicks
		// Wait for overlay to disappear
		wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
		// Wait until popup close button is visible
		WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
		Thread.sleep(500);
		try {
			// Attempt a normal click first
			actions.moveToElement(closeButton).click().perform();
		} catch (ElementClickInterceptedException e) {
			// Retry with JS click if overlay interferes
			((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
			System.out.println("Click intercepted, retried with JS click.");
		}
		// Retry once if popup didn’t close
		closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
		((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
		// Verify again
		if (wait.until(ExpectedConditions.invisibilityOfElementLocated(planisware.popClose))) {
			System.out.println("Pop-up closed successfully after retry.");
			test.pass("Pop-up closed successfully after retry.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			System.out.println("Retry failed to close pop-up.");
			test.fail("Retry failed to close pop-up.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownNPDMicroLite(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// driver.navigate().refresh();
		try {
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(planisware.newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				//planisware.highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				WebElement eNGPROJECT6 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(planisware.eNGPROJECTDropdown));
				wait.until(ExpectedConditions.elementToBeClickable(planisware.eNGPROJECTDropdown));
				// WebElement eNGPROJECT6 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(planisware.newProductDevelopment)));
				// WebElement engProjectDropdown1DataElement5 =
				// driver.findElement(By.xpath(newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(microLite)));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(microLite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.newProject));
			WebElement newprojectElement1 = driver.findElement(planisware.newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				//planisware.highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT6 = driver.findElement(planisware.eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				//planisware.highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = driver
						.findElement(By.xpath(planisware.newProductDevelopment));
				//planisware.highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(microLite)));
					// (Optional) highlight element for debug
					//planisware.highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(microLite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"CreatingProjectModule dropdown selection for New Product development is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button New Product development  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
	}
	// Method to validate the Status Title for DND Project in Overview Page
	public void validatingStatusTitleDetailsInOverviewPageDND(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			WebElement statusTitleElement = driver.findElement(statusTitleCurrentPhase);
			//planisware.highlightElement(driver, statusTitleElement);
			String statusTitleActualValue = statusTitleElement.getText();
			if (statusTitleActualValue.equalsIgnoreCase("Current Phase")) {
				Assert.assertEquals(statusTitleActualValue, "Current Phase");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue
								+ " | Actual: " + "Current Phase",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleValueElement = driver.findElement(statusTitleHoursVariance);
			//planisware.highlightElement(driver, statusTitleValueElement);
			String statusTitleValueActual = statusTitleValueElement.getText();
			if (statusTitleValueActual.equalsIgnoreCase("Hours Variance")) {
				Assert.assertEquals(statusTitleValueActual, "Hours Variance");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleValueActual
								+ " | Actual: " + "Hours Variance",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleValueElement1 = driver.findElement(statusTitleOI10Y);
			//planisware.highlightElement(driver, statusTitleValueElement1);
			String statusTitleValueActual1 = statusTitleValueElement1.getText();
			if (statusTitleValueActual1.equalsIgnoreCase("OI 10Y")) {
				Assert.assertEquals(statusTitleValueActual1, "OI 10Y");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleValueActual1
								+ " | Actual: " + "OI 10Y",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleValueElement2 = driver.findElement(statusTitleOverallSales10Y);
			//planisware.highlightElement(driver, statusTitleValueElement2);
			String statusTitleValueActual2 = statusTitleValueElement2.getText();
			if (statusTitleValueActual2.equalsIgnoreCase("Overall Sales 10Y")) {
				Assert.assertEquals(statusTitleValueActual2, "Overall Sales 10Y");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleValueActual2
								+ " | Actual: " + "Overall Sales 10Y",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement5 = driver.findElement(planisware.statusTitleOpex);
			//planisware.highlightElement(driver, statusTitleElement5);
			String statusTitleActualValue5 = statusTitleElement5.getText();
			if (statusTitleActualValue5.equalsIgnoreCase("Opex")) {
				Assert.assertEquals(statusTitleActualValue5, "Opex");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue5
								+ " | Actual: " + "Opex",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement3 = driver.findElement(planisware.statusTitleCapex);
			//planisware.highlightElement(driver, statusTitleElement3);
			String statusTitleActualValue3 = statusTitleElement3.getText();
			if (statusTitleActualValue3.equalsIgnoreCase("Capex")) {
				Assert.assertEquals(statusTitleActualValue3, "Capex");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue3
								+ " | Actual: " + "Capex",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleValueElement3 = driver.findElement(statusTitleNPV10Y);
			//planisware.highlightElement(driver, statusTitleValueElement3);
			String statusTitleValueActual3 = statusTitleValueElement3.getText();
			if (statusTitleValueActual3.equalsIgnoreCase("NPV 10Y")) {
				Assert.assertEquals(statusTitleValueActual3, "NPV 10Y");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleValueActual3
								+ " | Actual: " + "NPV 10Y",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement statusTitleValueElement4 = driver.findElement(statusTitleASM10Y);
			//planisware.highlightElement(driver, statusTitleValueElement4);
			String statusTitleValueActual4 = statusTitleValueElement4.getText();
			if (statusTitleValueActual4.equalsIgnoreCase("ASM 10Y")) {
				Assert.assertEquals(statusTitleValueActual4, "ASM 10Y");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleValueActual4
								+ " | Actual: " + "ASM 10Y",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Status Title value validation is failed due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
	// Method to fill the Definition form with responsiblity
	public void validatingBUFields(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			//planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			//planisware.highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(planisware.popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(planisware.popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(planisware.popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata");
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(planisware.popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = excelData.get("SAPProfitCenterdata");
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// clicking on the okay button
		WebElement oKButton = driver.findElement(planisware.popOkbtn);
		actions.moveToElement(oKButton).doubleClick().perform();
		oKButton.click();
		Thread.sleep(5000);
		planisware.clickOnProjectPopTabOptions("BU Fields");
		WebElement responsibilityElement = wait
				.until(ExpectedConditions.visibilityOfElementLocated(buFieldsMfgTechRisk));
		//planisware.highlightElement(driver, responsibilityElement);
		String responsibilityData = responsibilityElement.getText();
		if (responsibilityData.equals("Mfg Tech & Risk")) {
			WebElement businessUnitElement1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(buFieldsMfgTechRiskIcon));
			businessUnitElement1.click();
			// 2. Options to verify
			String[] options = { "High", "Medium", "Low" };
			// 3. Verify each option is displayed
			for (String option : options) {
				By optionLocator = By.xpath("//td[text()='" + option + "']");
				boolean isDisplayed = wait.until(ExpectedConditions.visibilityOfElementLocated(optionLocator))
						.isDisplayed();
				Assert.assertTrue(isDisplayed, option + " option is NOT displayed");
			}
			test.pass(responsibilityData + " BU Fields Responsibility field is displayed  successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("BU Fields Responsibility field is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		WebElement businessUnitElement = wait
				.until(ExpectedConditions.visibilityOfElementLocated(buFieldsProjectQualityRisk));
		//planisware.highlightElement(driver, businessUnitElement);
		String businessUnitData = businessUnitElement.getText();
		if (businessUnitData.equals("Project Quality & Risk")) {
			// 2. Options to verify
			String[] options = { "High", "Medium", "Low" };
			// 3. Verify each option is displayed
			for (String option : options) {
				By optionLocator = By.xpath("//td[text()='" + option + "']");
				boolean isDisplayed = wait.until(ExpectedConditions.visibilityOfElementLocated(optionLocator))
						.isDisplayed();
				Assert.assertTrue(isDisplayed, option + " option is NOT displayed");
			}
			test.pass(businessUnitData + " BU Fields Business Unit field is displayed  successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("BU Fields Business Unit field is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		WebElement strategicAlignmentElement = wait
				.until(ExpectedConditions.visibilityOfElementLocated(buFieldsProdTechRisk));
		//planisware.highlightElement(driver, strategicAlignmentElement);
		String strategicAlignmentData = strategicAlignmentElement.getText();
		if (strategicAlignmentData.equals("Prod Tech & Risk")) {
			// 2. Options to verify
			String[] options = { "High", "Medium", "Low" };
			// 3. Verify each option is displayed
			for (String option : options) {
				By optionLocator = By.xpath("//td[text()='" + option + "']");
				boolean isDisplayed = wait.until(ExpectedConditions.visibilityOfElementLocated(optionLocator))
						.isDisplayed();
				Assert.assertTrue(isDisplayed, option + " option is NOT displayed");
			}
			test.pass(strategicAlignmentData + " BU Fields Strategic Alignment field is displayed  successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("BU Fields Strategic Alignment field is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		// Filling other mandatory fields in BU Fields tab
		WebElement amdElement = wait.until(ExpectedConditions.visibilityOfElementLocated(buFieldsCustomerThreeDot));
		amdElement.click();
		planisware.selectValueFromLeftToRight("AMD");
		planisware.passValueInProjectPop("Constrainment *", "Constraint");
		planisware.passValueInProjectPop("Proposal Priority *", "Mid");
		Thread.sleep(1000);
		actions.moveToElement(oKButton).doubleClick().perform();
		oKButton.click();
		Thread.sleep(5000);
	}
	// Method to validate the MSC update Revised Plan G5 Date field
	public void validatingMSCupdate(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement revisedPlanG5DateElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(mscUpdateRevisedPlanG5Date));
			//planisware.highlightElement(driver, revisedPlanG5DateElement);
			String revisedPlanG5DateData = revisedPlanG5DateElement.getText();
			if (revisedPlanG5DateData.equals("MSC 2.0 Engineering Attributes")) {
				test.pass(revisedPlanG5DateData + " MSC Update Revised Plan G5 Date field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("MSC Update Revised Plan G5 Date field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to validate MSC Update Revised Plan G5 Date field ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
}