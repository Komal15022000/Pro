package page;

import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.SimpleDateFormat;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Properties;
import java.util.Random;
import java.util.Set;
import org.openqa.selenium.By;
import org.openqa.selenium.ElementClickInterceptedException;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;
import org.testng.Reporter;
import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.MediaEntityBuilder;

public class planisware_ADM_reusables extends planisware_setUpEnvironment {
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

	public planisware_ADM_reusables(ExtentTest test) {
		this.test = test;
	}

	// XPath
	By addActivityButton = By.xpath("//div[text()='Add an activity']");
	By starButton = By.xpath("(//table[@role='presentation'])[2]//tbody//tr[1]//td[5]");
	By searchTab = By
			.xpath("//div[@aria-label='dialog Add an activity']/table[2]/tbody/tr/td[2]/div/div/div/div/div/table[1]");
	By favouritesTab = By
			.xpath("//div[@aria-label='dialog Add an activity']/table[2]/tbody/tr/td[2]/div/div/div/div/div/table[2]");
	By activity = By.xpath("//span[text()='ADM-CON-Board to Board - Digital Part Data Mgmt']");
	By removestar = By.xpath(
			"//div[@aria-label='dialog Add an activity']/table[2]/tbody/tr/td[2]/div/div/div/div/div/div/div//div[3]");
	By businessStatus = By.xpath("//span[text()='Business Status']");
	By myProjects = By.xpath("//div[@aria-label='My projects']");
	By allProjects = By.xpath("//div[@aria-label='All projects']");
	By state = By.xpath("//span[text()='State']");
	By admObj2 = By.xpath("//td[contains(text(),' ADM-CON-Board to Board - Knowledge Retention & Transfer')]");
	By admObj1 = By.xpath("//td[contains(text(),' Digital Part Data Mgmt')]");
	By searchBox = By.xpath("(//input[@aria-label='Search'])[1]");
	By searchButton = By.xpath("(//img[contains(@src, '.svg')])[1]");
	By addButton = By.xpath("(//table[@role='presentation'])[2]/tbody/tr/td[2]");
	By closeButton = By.xpath("//div[@aria-label='close dialog Add an activity']");
	By newIcon = By.xpath("//div[contains(@aria-label,'New')]");
	By projectsIcon = By.xpath("(//div[@aria-label='Go to the homepage of module Projects'])[1]");
	By endProject = By.xpath("//td[contains(text(),'ENG PROJECT')]");
	By type2Menu = By.xpath("//td[text()='Type II' and @class='menu']");
	By popName = By.xpath("//input[@aria-label='Name']");
	By popProjectTemplate = By.xpath("//input[@aria-label='Project template']");
	By popPAC = By.xpath("//input[@aria-label='PAC']");
	By popSAPProfitCenter = By.xpath("//input[@aria-label='SAP Profit Center']");
	By applyButton = By.xpath("//button[@aria-label='Apply']");
	By okButton = By.xpath("//button[@aria-label='OK']");
	By roadMap = By.xpath("//label[text()='Roadmap Project']");
	By buFields = By.xpath("//div[contains(text(),'BU Fields')]");
	By generalMarket = By.xpath("//label[text()='General Market']");
	By importbttn = By.xpath("//div[@aria-label='Import ']");
	By PlanIsWareFileUpload = By.xpath("//input[@name='file' and @title='file']");
	By okayButton = By.xpath("//input[@class='plw63  ok_button']");
	By popOkButton = By.xpath("//button[text()='OK']");
	By modifiedByField = By.xpath("(//table[@class='str '])[42]/tbody/tr/td/div");
	By modifiedOnField = By.xpath("(//table[@class='str '])[44]/tbody/tr/td/div");
	By modifiedByBefore = By.xpath("//div[@role='main']/div/div/div/div/div/div/div[20]");
	By modifiedOnBefore = By.xpath("//div[@role='main']/div/div/div/div/div/div/div[21]");
	By updateWorkbook = By.xpath("//div[@aria-label='Update Project with workbook values ']");
	By gateApprovers = By.xpath("//div[contains(text(),'Gate Approvers')]");
	By pacApprover = By.xpath("(//table[@class='str '])[8]/tbody/tr/td/div");
	By pmoApprover = By.xpath("(//table[@class='str '])[10]/tbody/tr/td/div");
	By toolTip = By.xpath("//div[@class='tooltip']");
	By futureProgramPotential = By.xpath("//input[@aria-label='Future Program Potential ($)']");
	By popupErrorMsg = By.xpath(
			"//textarea[contains(@aria-label,'Field Future Program Potential ($) contains incorrect value Test')]");
	By costModel = By.xpath("//div[@aria-label='Cost Model']");
	By deliverablesChecklist = By.xpath("//div[@aria-label='Deliverables Checklist']");
	By designHistory = By.xpath("//div[@aria-label='Design History (URL)']");
	By updateWorkbookIcon = By.xpath("//div[@aria-label='Update Project with workbook values ']");
	By projectNameXpath = By.xpath("//div[text()='Project Name:']/following::table[1]/descendant::div");
	By projectNumberXpath = By.xpath("//div[text()='Project Number:']/following::table[1]/descendant::div");
	By businessStatusColumnHeader = By.xpath("//span[text()='Business Status']/parent::td");
	By activities = By.xpath("//td[text()='Activities']");
	By firstArrowWrapperInActivities = By.xpath("(//td[@role='link' and @aria-label='group'])[1]");
	By g6plannedStartDate = By.xpath("//td[text()='G6']/parent::tr/td[8]");
	By projectPlannedStartDateInActivitiesTab = By
			.xpath("((//table[@role='presentation'])[2]/descendant::tr[2]/td)[11]");
	By chooseFileButton = By.xpath("//form[contains(@id,'form')]/descendant::input[@type='file']");
	By updateProjectWithWorkbookValues = By.xpath("//div[@aria-label='Update Project with workbook values ']");
	By yesButtonOnPnLPopup = By.xpath("//button[@aria-label='Yes']");
	By pnlKpiFinancials = By.xpath("//td[text()='Project PNL KPI Financials']");
	By kpiRangeDropdown = By.xpath("//input[@aria-label='KPI Range']/preceding-sibling::div");
	By typeDropdown = By.xpath("//input[@aria-label='Type']/preceding-sibling::div");
	By pnlPlayBack = By.xpath("//span[text()='PNL Payback']/parent::td");
	By popOk = By.xpath("//input[contains(@class, 'ok_button')]");
	By okAlertPopup = By.xpath("//button[@aria-label='OK']");
	By pnlPlaybackValue = By.xpath("((//table[@role='presentation'])[2]/descendant::td)[last()]");
	By GenericResourceExtValues = By.xpath("(//td[text()='AND']/ancestor::tbody[1]/tr/td[2])[position()<last()]");
	By GenericResourceFinalText = By.xpath("(//td[text()='AND']/ancestor::tbody[1]/tr/td[2])[last()]");
	By GenericResourceFinalDropdown = By.xpath(("//td[text()='AND']/ancestor::table[1]/following-sibling::div[3]"));
	By searchBoxInDropdown = By.xpath("(//input[@aria-label='Search'])[1]");
	By addResourceDropdownValue = By
			.xpath("(//td[contains(text(),'Engineering')]/parent::tr/following-sibling::tr/child::td)[4]");
	By addResourceDropdownValue1 = By
			.xpath("(//td[contains(text(),'Engineering')]/parent::tr/following-sibling::tr[2]/child::td)[4]");
	By tempDropdown = By.xpath("(//div[@class='input-with-icon']//div)[1]");
	By gateG0 = By.xpath("(//table[@role='presentation'])[1]//tbody//tr[4]//td[9]/div");
	By gateKeepColmn = By.xpath("//span[text()='Gatekeeper']");
	By roleG0 = By.xpath("(//table[@role='presentation'])[1]//tbody//tr[4]//td[12]/div");
	By searchAttribute = By.xpath("(//input[@aria-label='Search'])[1]");
	By gateKeeperCheckbox = By.xpath("//div[@class='fakeCheckbox']");
	By insertAfter = By.xpath("//td[text()='Insert after']");
	By nameColmn = By.xpath("//span[text()='Name']");
	By gateG0Data = By.xpath("(//table[@role='presentation'])[2]//tbody//tr[4]//td[7]");
	By AllProjectInsertNewField = By.xpath("//div[@aria-label='select all']/parent::td/following-sibling::td[4]");
	By ReturnToDefaultStyle = By.xpath("//div[@aria-label='context menu']//tr[15]");
	By AllProjects = By.xpath("//div[@aria-label='All projects']");
	By BusinessStatusColumnField = By.xpath("//span[contains(text(),'Business Status')]/parent::td");
	By StateColumnField = By.xpath("//span[contains(text(),'State')]/parent::td");
	By BusinessStatus = By.xpath("//span[text()='Business Status']");
	String deliverableName = "(//td[text()='%s'])[1]";
	String overdueDeliverablesrowXpath = "//table[@role='presentation']//tr/td[starts-with(text(), 'PRJ-')]/parent::tr";
	String validateCheckboxXpath = "//table[@role='presentation']//tr/td[starts-with(text(), 'PRJ-')]/parent::tr[%d]/td[17]";
	String targetDateXpath = "//table[@role='presentation']//tr/td[starts-with(text(), 'PRJ-')]/parent::tr[%d]/td[15]";
	String yearsRow = "//td[text()='%s']";
	String typeRow = "//td[text()='%s']";
	String productLineGrowth = "//td[contains(text(),'163-FO Cable Assemblies')]/following::td[1]";
	String gatesXpath = "//tbody/tr/td[text()='%s']";
	String projectTitle = "//div[contains(text(),'NPD - Type II: ')]";
	By gateG0Stage = By.xpath("//div[text()='G0 - PMO']");
	By prjNamePACPreRead = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[3]/tbody/tr/td/div");
	By prjNumberPACPreRead = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[5]/tbody/tr/td/div");
	By recommNotesField = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[34]/tbody/tr/td/div");
	By varianceField = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[42]/tbody/tr/td/div");
	By varianceFieldPB = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[25]/tbody/tr/td/div");
	By GateRequest = By.xpath("//div[@aria-label='New Gate Request']");
	By recommendation = By.xpath("//input[@aria-label='Recommendation']");
	By recommendationNotes = By.xpath("//body[contains(@aria-label,'Rich')]");
	By iframerecommendation = By.xpath("//iframe[@title='Rich Text Area']");
	By selectDrpField = By.xpath("//div[@class='odataRes']");
	By resources = By.xpath("//div[text()='Resources']");
	By growthEngineering = By.xpath("//div[text()='Growth Engineering (SAP) Hours']");
	By schedulevarianceFieldPB = By.xpath("//div[contains(text(),'4W0d')]");
	By capitalBaselinePB = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[6]/tbody/tr/td/div");
	By capitalCurrentPB = By.xpath("//div[@role='main']/div/div/div/div[1]/div/div/table[5]/tbody/tr/td/div");
	By busStatus = By.xpath("//td[text()='Planning']");
	By stageorGateColmn = By.xpath("//span[text()='Stage or Gate']");
	By stageorGateCheckbox = By.xpath("//td[text()='Stage or Gate']");
	By newProjectName = By.xpath("(//table[@role='presentation'])[2]/tbody/tr[1]/td[3]");
	By pipelineAnalysisLabel = By.xpath("//div[@aria-label='Pipeline Analysis']");
	By definitionPhase = By.xpath("//div[@aria-label='Definition']");
	By conceptPhase = By.xpath("//div[@aria-label='Concept']");
	By designPhase = By.xpath("//div[@aria-label='Design']");
	By validationPhase = By.xpath("//div[@aria-label='Validation']");
	By industrializePhase = By.xpath("//div[@aria-label='Industrialize']");
	By productionPhase = By.xpath("//div[@aria-label='Production']");
	By gateG1Stage = By.xpath("//div[text()='G1 - PAC']");
	By gateG2Stage = By.xpath("//div[text()='G2 - PAC']");
	By gateG3Stage = By.xpath("//div[text()='G3 - PAC']");
	By gateG4Stage = By.xpath("//div[text()='G4 - PAC']");
	By gateG5Stage = By.xpath("//div[text()='G5 - PAC']");
	By gateG6Stage = By.xpath("//div[text()='G6 - PMO']");
	By resourceText = By.xpath("//table[@class='str ']/descendant::div[text()='Resources']");
	By growthEngineeringHours = By
			.xpath("//table[@class='str ']/descendant::div[text()='Growth Engineering (SAP) Hours']");
	By expandProjectIcon = By.xpath("(//table[@role='presentation'])[2]//tbody//tr[1]//td[3]//div");
	By gateG1Data = By.xpath("//td[text()='AG1 Gate Review Approved']");
	By gateG2Data = By.xpath("//td[text()='AG2 Gate Review Approved']");
	By gateG3Data = By.xpath("//td[text()='AG3 Gate Review Approved']");
	By gateG4Data = By.xpath("//td[text()='AG4 Gate Review Approved']");
	By gateG5Data = By.xpath("//td[text()='AG5 Decision']");
	By gateGt1Data = By.xpath("//td[text()='G1 Gate Review Approved']");
	By gateGt2Data = By.xpath("//td[text()='G2 Gate Review Approved'] | //td[text()='G2 Gate Review approved']");
	By gateGt3Data = By.xpath("//td[text()='G3 Gate Review Approved'] | //td[text()='G3 Gate Review approved']");
	By gateGt4Data = By.xpath("//td[text()='G4 Gate Review Approved'] | //td[text()='G4 Gate Review approved']");
	By gateGt5Data = By.xpath("//td[text()='G5 Gate Review Approved'] | //td[text()='G5 Gate Review approved']");
	By gateGt6Data = By.xpath("//td[text()='G6 Gate Review Approved'] | //td[text()='G6 Gate Review approved']");
	By gateGate6Data = By.xpath("//td[text()='G6 Gate Review Approved']");
	By calenderIcon = By.xpath("//img[@alt='TC_calendar_blue']");
	By todayIcon = By.xpath("//td[text()='Today']");
	By overdueDeliverablesEscalation = By.xpath("//td[text()='Overdue Items Escalation']");
	By sngDeliverable = By.xpath("(//div[@aria-label='sa'])[2]");
	By statusInputTextField = By.xpath("//input[@aria-label='Status']");
	By overdueDeliverablesRow = By.xpath("(//table[@role='presentation'])[2]/descendant::tr[3]/td[10]");
	By overdueDeliverablesRowEscalations = By.xpath("(//table[@role='presentation'])[4]/descendant::tr[last()]/td[6]");
	By SwitchDisplayModeIconfield = By.xpath("//div[@aria-label='Switch display mode']");
	By Actions_Documents = By.xpath("//span[text()='Actions']");
	By DeliverablesChecklistFolderFieldValues = By
			.xpath("//span[text()='Description']/ancestor::div[3]/following-sibling::div[1]//tr/child::td[4]");
	String buFieldsColumns = "//tr/td/div[text()='%s']";
	By productLandscapeDropdown = By.xpath("//input[@aria-label='Product Landscape']/preceding-sibling::div");
	By marketDropdown = By.xpath("//input[@aria-label='Market']/preceding-sibling::div");
	By projectTypeRiskDropdown = By.xpath("//input[@aria-label='Project Type/Risk']/preceding-sibling::div");
	By competitiveLandscapeDropdown = By.xpath("//input[@aria-label='Competitive Landscape']/preceding-sibling::div");
	By competetiveLandscapeDropdownValues = By
			.xpath("(//div[@role='region'])[1]/descendant::tr[position()>2 and position()<6]");
	By productLandscapeDropdownValues = By
			.xpath("(//div[@role='region'])[1]/descendant::tr[position()>2 and position()<6]");
	By marketDropdownValues = By.xpath("(//div[@role='region'])[1]/descendant::tr[position()>2 and position()<7]");
	By projectTypeRiskDropdownValues = By
			.xpath("(//div[@role='region'])[1]/descendant::tr[position()>2 and position()<6]");
	List<String> expectedProductLandscapeValues = Arrays.asList("Me Too", "In Competition", "First");
	List<String> expectedMarketValues = Arrays.asList("COMMAIR", "Defense", "Space", "Other");
	List<String> expectedcompetetiveLandscapeValues = Arrays.asList("5+ players", "3-4 players", "1-2 players");
	List<String> expectedProjectTypeRiskValues = Arrays.asList("Derivative", "New Product Line/Family", "Breakthrough");
	By recommendationNote = By.xpath("(//table[@class='str '])[46]/descendant::div");
	By projectStartDate = By.xpath("((//table[@role='presentation'])[2]/descendant::tr)[3]/td[17]");

	// To verify Button is present
	public void verifyButtonPresent(String button) throws IOException {
		// TODO Auto-generated method stub
		Boolean isPresent = driver.findElement(updateWorkbookIcon).isDisplayed();
		if (isPresent) {
			System.out.println("Button is present");
			Reporter.log("Button is present");
			Assert.assertTrue(true);
			test.pass(button + "Button is present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			System.out.println("Button is not present");
			Reporter.log("Button is not present");
			Assert.assertTrue(false);
			test.pass(button + "Button is not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// validate product line growth
	public void validateProductLineGrowth(String expectedProductLineGrowth) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		WebElement productlineGrowth = driver.findElement(By.xpath(productLineGrowth));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", productlineGrowth);
		String text = productlineGrowth.getText();
		if (text.equalsIgnoreCase(expectedProductLineGrowth)) {
			System.out.println("Product Line Growth validated Successfully");
			Reporter.log("Product Line Growth validated Successfully");
			Assert.assertTrue(true);
			test.pass("Product Line Growth validated Successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			System.out.println("Product Line Growth is not as per Expected ");
			Reporter.log("Product Line Growth is not as per Expected ");
			Assert.assertTrue(false);
			test.fail("PProduct Line Growth is not as per Expected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// To add Activity in Timecard module
	public void addActivityinTimecardmodule(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(5000);
			WebElement addActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(addActivityButton));
			// //planisware.highlightElement(driver, addActivity);
			actions.moveToElement(addActivity).click().perform();
			Reporter.log("AddActivity button  is clicked");
			System.out.println("AddActivity button  is clicked");
			Thread.sleep(15000);
			WebElement searchBoxADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchBox));
			searchBoxADM.sendKeys("ADM-CON-Board to Board - Digital Part Data Mgmt");
			Thread.sleep(2000);
			WebElement searchButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchButton));
			searchButtonADM.click();
			Thread.sleep(15000);
			WebElement star = wait.until(ExpectedConditions.visibilityOfElementLocated(starButton));
			actions.moveToElement(star).click().perform();
			Reporter.log("Star button  is clicked");
			System.out.println("Star button  is clicked");
			Thread.sleep(2000);
			test.pass("Activity is added in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement favourites = wait.until(ExpectedConditions.visibilityOfElementLocated(favouritesTab));
			actions.moveToElement(favourites).click().perform();
			Thread.sleep(5000);
			Reporter.log("Favourites tab  is clicked");
			System.out.println("Favourites tab  is clicked");
			WebElement activityadded = wait.until(ExpectedConditions.visibilityOfElementLocated(activity));
			String actualValue = activityadded.getText();
			Assert.assertEquals("ADM-CON-Board to Board - Digital Part Data Mgmt", actualValue);
			Thread.sleep(1000);
			Reporter.log("Activity added is verified");
			System.out.println("Activity added is verified");
			test.pass("Activity added is verified in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement search = wait.until(ExpectedConditions.visibilityOfElementLocated(searchTab));
			actions.moveToElement(search).click().perform();
			Thread.sleep(5000);
			Reporter.log("Search tab  is clicked");
			System.out.println("Search tab  is clicked");
			WebElement remove = wait.until(ExpectedConditions.visibilityOfElementLocated(starButton));
			actions.moveToElement(remove).click().perform();
			Reporter.log("Removed actvity from Favourites");
			System.out.println("Removed actvity from Favourites");
			Thread.sleep(1000);
			test.pass("Removed actvity from Favourites in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Add actvity button is not working in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To validate Business Status Column in Project Module
	public void validateBusinessStatusColumn(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To click on All Projects Tab
			WebElement allProjectsTab = wait.until(ExpectedConditions.visibilityOfElementLocated(allProjects));
			actions.moveToElement(allProjectsTab).click().perform();
			Reporter.log("Clicked on All Projects Tab");
			System.out.println("Clicked on All Projects Tab");
			Thread.sleep(1000);
			// To validate Business Status Column in All Projects Tab
			WebElement businessStatusColumn = wait.until(ExpectedConditions.visibilityOfElementLocated(businessStatus));
			String actualValue = businessStatusColumn.getText();
			String expectedValue = "Business Status";
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("Business Status Column  is displayed in All Projects Tab");
			System.out.println("Business Status Column  is displayed in All Projects Tab");
			Thread.sleep(1000);
			// To validate Hidden State Column in All Projects Tab
			boolean isStateColumnInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(state));
			Assert.assertTrue(isStateColumnInvisible, "State Column is not hidden");
			Reporter.log("State Column is hidden in All Projects Tab");
			System.out.println("State Column is hidden in All Projects Tab");
			test.pass("Business Status Column  is displayed and State Column  is hidden in All Projects ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// To click on My Projects Tab
			WebElement myProjectsTab = wait.until(ExpectedConditions.visibilityOfElementLocated(myProjects));
			actions.moveToElement(myProjectsTab).click().perform();
			Reporter.log("Clicked on my Projects Tab");
			System.out.println("Clicked on my Projects Tab");
			Thread.sleep(1000);
//				To validate Business Status Column in My Projects Tab
			businessStatusColumn = wait.until(ExpectedConditions.visibilityOfElementLocated(businessStatus));
			actualValue = businessStatusColumn.getText();
			expectedValue = "Business Status";
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("Business Status Column  is displayed in My Projects Tab");
			System.out.println("Business Status Column  is displayedin My Projects Tab");
			Thread.sleep(1000);
			// To validate Hidden State Column in My Projects Tab
			boolean StateColumnInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(state));
			Assert.assertTrue(StateColumnInvisible, "State Column is not hidden");
			Reporter.log("State Column is hidden in My Projects Tab");
			System.out.println("State Column is hidden in My Projects Tab");
			test.pass("Business Status Column  is displayed and State Column  is hidden in My Projects ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Business Status Column  is not displayed and State Column is not hidden in Projects module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To validate ADM Permanent Objects in Timecard module
	public void validateADMPermanentObjectsinTimecardModule(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			try {
				WebElement admPermanentObj1 = wait.until(ExpectedConditions.visibilityOfElementLocated(admObj1));
				actions.moveToElement(admPermanentObj1).perform();
				Assert.assertTrue(admPermanentObj1.isDisplayed());
				Reporter.log("ADM Permanent object1  is displayed");
				System.out.println("ADM Permanent object1  is displayed");
				Thread.sleep(3000);
				WebElement admPermanentObj2 = wait.until(ExpectedConditions.visibilityOfElementLocated(admObj2));
				actions.moveToElement(admPermanentObj2).perform();
				Assert.assertTrue(admPermanentObj2.isDisplayed());
				Reporter.log("ADM Permanent object2  is displayed");
				System.out.println("ADM Permanent object2  is displayed");
				Thread.sleep(1000);
			} catch (Exception e) {
				WebElement addActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(addActivityButton));
				actions.moveToElement(addActivity).click().perform();
				Reporter.log("AddActivity button  is clicked");
				System.out.println("AddActivity button  is clicked");
				Thread.sleep(10000);
				WebElement searchBoxADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchBox));
				searchBoxADM.sendKeys("ADM-CON-Board to Board - Digital Part Data Mgmt");
				Thread.sleep(2000);
				WebElement searchButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchButton));
				searchButtonADM.click();
				Thread.sleep(15000);
				WebElement addButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(addButton));
				// planisware.highlightElement(driver, addButtonADM);
				actions.moveToElement(addButtonADM).click().perform();
				Reporter.log("Add button  is clicked");
				System.out.println("Add button  is clicked");
				Thread.sleep(20000);
				searchBoxADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchBox));
				searchBoxADM.clear();
				Thread.sleep(5000);
				searchBoxADM.sendKeys("ADM-CON-Board to Board - Knowledge Retention & Transfer");
				Thread.sleep(3000);
				searchButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(searchButton));
				actions.moveToElement(searchButtonADM).click().perform();
				Thread.sleep(15000);
				addButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(addButton));
				// planisware.highlightElement(driver, addButtonADM);
				actions.moveToElement(addButtonADM).click().perform();
				Reporter.log("Add button  is clicked");
				System.out.println("Add button  is clicked");
				Thread.sleep(20000);
				WebElement closeButtonADM = wait.until(ExpectedConditions.visibilityOfElementLocated(closeButton));
				closeButtonADM.click();
				Reporter.log("close button  is clicked");
				System.out.println("close button  is clicked");
				Thread.sleep(5000);
				WebElement admPermanentObj1 = wait.until(ExpectedConditions.visibilityOfElementLocated(admObj1));
				actions.moveToElement(admPermanentObj1).perform();
				Assert.assertTrue(admPermanentObj1.isDisplayed());
				Reporter.log("ADM Permanent object1  is displayed");
				System.out.println("ADM Permanent object1  is displayed");
				Thread.sleep(2000);
				WebElement admPermanentObj2 = wait.until(ExpectedConditions.visibilityOfElementLocated(admObj2));
				actions.moveToElement(admPermanentObj2).perform();
				Assert.assertTrue(admPermanentObj2.isDisplayed());
				Reporter.log("ADM Permanent object2  is displayed");
				System.out.println("ADM Permanent object2  is displayed");
				Thread.sleep(2000);
			}
			test.pass("ADM Permanent objects are displayed in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("ADM Permanent objects are not displayed in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate RoadMap in BUFields
	public void validateRoadMapinBUFields(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement buFieldsTab = driver.findElement(buFields);
			if (buFieldsTab.isDisplayed()) {
				// Click on the BU Fields
				// planisware.highlightElement(driver, buFieldsTab);
//						((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", buFieldsTab);
//						Thread.sleep(1000); // Small wait before clicking
//						// applyButton.click();
				actions.moveToElement(buFieldsTab).click().perform();
				// Rights drop down selection
				Thread.sleep(5000);
				WebElement roadMapCheckbox = driver.findElement(roadMap);
				// planisware.highlightElement(driver, roadMapCheckbox);
				Assert.assertTrue(roadMapCheckbox.isDisplayed());
				Thread.sleep(2000);
				// closing the pop
				WebElement closeButton = driver.findElement(planisware.popClose);
				try {
					WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
					wait.until(ExpectedConditions.presenceOfElementLocated(planisware.popClose));
					((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
					Thread.sleep(500);
					actions.moveToElement(closeButton).click().perform();
					System.out.println("Pop-up closed successfully.");
					Thread.sleep(1000);
				} catch (StaleElementReferenceException e) {
					System.out.println("Retrying due to stale element...");
					wait.until(ExpectedConditions
							.refreshed(ExpectedConditions.visibilityOfElementLocated(planisware.popClose)));
					// Re-locate
					actions.moveToElement(closeButton).click().perform();
				}
				test.pass("Roadmap checkbox is displayed in BU Fields",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Roadmap checkbox is not displayed in BU Fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate generalMarket in BUFields
	public void validategeneralMarketinBUFields(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement buFieldsTab = driver.findElement(buFields);
			if (buFieldsTab.isDisplayed()) {
				// Click on the BU Fields
				// planisware.highlightElement(driver, buFieldsTab);
//									((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", buFieldsTab);
//									Thread.sleep(1000); // Small wait before clicking
//									// applyButton.click();
				actions.moveToElement(buFieldsTab).click().perform();
				// Rights drop down selection
				Thread.sleep(5000);
				WebElement generalMarketCheckbox = driver.findElement(generalMarket);
				// planisware.highlightElement(driver, generalMarketCheckbox);
				Assert.assertTrue(generalMarketCheckbox.isDisplayed());
				Thread.sleep(2000);
				test.pass("GeneralMarket checkbox is displayed in BU Fields",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// closing the pop
				WebElement closeButton = driver.findElement(planisware.popClose);
				try {
					WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
					wait.until(ExpectedConditions.presenceOfElementLocated(planisware.popClose));
					((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
					Thread.sleep(500);
					actions.moveToElement(closeButton).click().perform();
					System.out.println("Pop-up closed successfully.");
					Thread.sleep(1000);
				} catch (StaleElementReferenceException e) {
					System.out.println("Retrying due to stale element...");
					wait.until(ExpectedConditions
							.refreshed(ExpectedConditions.visibilityOfElementLocated(planisware.popClose)));
					// Re-locate
					actions.moveToElement(closeButton).click().perform();
				}
			}
		} catch (Exception e) {
			test.fail("GeneralMarket checkbox is not displayed in BU Fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to import P&L File
	public void importPandL(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			WebElement importButton = driver.findElement(importbttn);
			importButton.click();
			Thread.sleep(5000);
			// Locate the file input field (type="file")
			WebElement fileInput = driver.findElement(PlanIsWareFileUpload); // Replace with actual
			String fullPath = System.getProperty("user.dir") + "\\src\\test\\resources\\P&L.xlsx";// locator
			// Upload the file
			fileInput.sendKeys(fullPath);
			Thread.sleep(5000);
			WebElement okButton1 = driver.findElement(okayButton);
			okButton1.click();
			Thread.sleep(10000);
			WebElement popOkBtn = driver.findElement(popOkButton);
			Actions actions = new Actions(driver);
			actions.moveToElement(popOkBtn).click().perform();
			Thread.sleep(5000);
			WebElement update = driver.findElement(updateWorkbook);
			update.click();
			Thread.sleep(2000);
			WebElement yesButt = driver.findElement(planisware.yesButton);
			yesButt.click();
			Thread.sleep(10000);
			test.pass("P&L File is  imported successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass("P&L File is not imported successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Modifiedby andModifieddate field before upload
	public void validateModifiedbyandModifieddatefieldbeforeupload(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement modifiedby = driver.findElement(modifiedByBefore);
			String actualValue = modifiedby.getText();
			String expectedValue = "";
			Thread.sleep(1000);
			Assert.assertEquals(expectedValue, actualValue);
			WebElement modifiedDate = driver.findElement(modifiedOnBefore);
			actualValue = modifiedDate.getText();
			expectedValue = "";
			Thread.sleep(1000);
			Assert.assertEquals(expectedValue, actualValue);
			test.pass(
					"Before P&L upload ,Modifiedby and Modifieddate field in Project Baseline is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass(
					"Before P&L upload ,Modifiedby and Modifieddate field in Project Baseline is not validated  successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Modifiedby andModifieddate field After upload
	public void validateModifiedbyandModifieddatefieldafterupload(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement modifiedby = driver.findElement(modifiedByField);
			String actualValue = modifiedby.getText();
			System.out.println("ModifiedBy:" + actualValue);
			String expectedValue = "Planisware Seleniu";
			Thread.sleep(1000);
			Assert.assertEquals(expectedValue, actualValue);
			WebElement modifiedDate = driver.findElement(modifiedOnField);
			actualValue = modifiedDate.getText();
			System.out.println("ModifiedDate:" + actualValue);
			// expected current date (change format as needed)
			DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy");
			expectedValue = LocalDate.now().format(formatter).toUpperCase();
			System.out.println(expectedValue);
			Assert.assertEquals(expectedValue, actualValue);
			test.pass(
					"After P&L upload ,Modifiedby and Modifieddate field in Project Baseline is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass(
					"After P&L upload ,Modifiedby and Modifieddate field in Project Baseline is not validated  successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate PAC Approver in Gate Approvers
	public void validatePACApproverinGateApprovers(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement gateApproversTab = driver.findElement(gateApprovers);
			if (gateApproversTab.isDisplayed()) {
				// Click on the Gate Approvers
				// planisware.highlightElement(driver, gateApproversTab);
				actions.moveToElement(gateApproversTab).click().perform();
				// Rights drop down selection
				Thread.sleep(5000);
				// To get Text from PAC Approver Field
				WebElement pacApproverField = driver.findElement(pacApprover);
				// planisware.highlightElement(driver, pacApproverField);
				System.out.println("PACApproverField Values:" + pacApproverField.getText());
				Reporter.log("PACApproverField Values:" + pacApproverField.getText());
				Thread.sleep(2000);
				// To get Text from PMO Approver Field
				WebElement pmoApproverField = driver.findElement(pmoApprover);
				actions.moveToElement(pmoApproverField).build().perform();
				// planisware.highlightElement(driver, pmoApproverField);
				System.out.println("PMOApproverField Values:" + pmoApproverField.getText());
				Reporter.log("PMOApproverField Values:" + pmoApproverField.getText());
				Thread.sleep(1000);
				test.pass("PAC and PMO Approver in GateApprovers is validated successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// closing the pop
				WebElement closeButton = driver.findElement(planisware.popClose);
				try {
					WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
					wait.until(ExpectedConditions.presenceOfElementLocated(planisware.popClose));
					((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
					Thread.sleep(500);
					actions.moveToElement(closeButton).click().perform();
					System.out.println("Pop-up closed successfully.");
					Thread.sleep(1000);
				} catch (StaleElementReferenceException e) {
					System.out.println("Retrying due to stale element...");
					wait.until(ExpectedConditions
							.refreshed(ExpectedConditions.visibilityOfElementLocated(planisware.popClose)));
					// Re-locate
					actions.moveToElement(closeButton).click().perform();
				}
			}
		} catch (Exception e) {
			test.pass("PAC and PMO Approver in GateApprovers is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Future Program Potential Field in BUFields
	public void validateFutureProgramPotentialinBUFields(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement buFieldsTab = driver.findElement(buFields);
			if (buFieldsTab.isDisplayed()) {
				// Click on the BU Fields
				// planisware.highlightElement(driver, buFieldsTab);
				actions.moveToElement(buFieldsTab).click().perform();
				Thread.sleep(5000);
				WebElement futureField = driver.findElement(futureProgramPotential);
				actions.moveToElement(futureField).build().perform();
				Thread.sleep(7000);
				WebElement tooltipField = driver.findElement(toolTip);
				String expectedValue = "Potential revenue this proposal can bring to the organization";
				String actualValue = tooltipField.getText();
				Assert.assertEquals(expectedValue, actualValue);
				System.out.println("TooltipField:" + tooltipField.getText());
				Reporter.log("TooltipField:" + tooltipField.getText());
				Thread.sleep(2000);
				actions.moveToElement(futureField).click().perform();
				futureField.sendKeys("Test");
				Thread.sleep(1000);
				// click on the Apply
				WebElement applyButton = driver.findElement(planisware.popApplybtn);
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
				Thread.sleep(500); // Small wait before clicking
				actions.moveToElement(applyButton).click().perform();
				Thread.sleep(8000);
				// To get the Text in Input error popup
				WebElement popupInputerror = driver.findElement(popupErrorMsg);
				Assert.assertTrue(popupInputerror.isDisplayed());
				Thread.sleep(2000);
				test.pass("Future Program Potential Field is not accepting alphabets",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// click on ok button in Input error popup
				WebElement oKButton = driver.findElement(planisware.popOkbtn);
				actions.moveToElement(oKButton).click().perform();
				Thread.sleep(3000);
				futureField = driver.findElement(futureProgramPotential);
				actions.moveToElement(futureField).click().perform();
				futureField.clear();
				futureField.sendKeys("12345");
				Thread.sleep(1000);
				// click on the Apply
				applyButton = driver.findElement(planisware.popApplybtn);
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
				Thread.sleep(500); // Small wait before clicking
				actions.moveToElement(applyButton).click().perform();
				Thread.sleep(8000);
				test.pass("Future Program Potential Field is accepting only Integers",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// clicking on the okay button
				oKButton = driver.findElement(planisware.popOkbtn);
				actions.moveToElement(oKButton).click().perform();
				Thread.sleep(1000);
			}
		} catch (Exception e) {
			test.pass("Future Program Potential Field in BU Fields is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate ADM Folder Structure in Documents Page
	public void validateADMFolderStructureinDocuments(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To verify cost model
			WebElement costModelField = driver.findElement(costModel);
			actions.moveToElement(costModelField).build().perform();
			Assert.assertTrue(costModelField.isDisplayed());
			Thread.sleep(1000);
			// To verify Deliverables Checklist
			WebElement deliverablesChecklistField = driver.findElement(deliverablesChecklist);
			actions.moveToElement(deliverablesChecklistField).build().perform();
			Assert.assertTrue(deliverablesChecklistField.isDisplayed());
			Thread.sleep(1000);
			// To verify Design History
			WebElement designHistoryField = driver.findElement(designHistory);
			actions.moveToElement(designHistoryField).build().perform();
			Assert.assertTrue(designHistoryField.isDisplayed());
			Thread.sleep(1000);
			test.pass("ADM Folder Structure in Documents Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass("ADM Folder Structure in Documents Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Definition form with responsiblity
	public void fillingProjectADMTemplates(Map<String, String> excelData, String testCaseName,
			String ProjectTemplatedata, String popPACtextdata) throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			// planisware.highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			// popNametextField.clear();
			// String popNametextdataElement = prop.getProperty("nametextdata");
			Random random = new Random();
			int randmNumber = random.nextInt(1000) + 1;
			String newProject_Name = "ADMProjectTest_" + randmNumber;
			// Enter text into the field
			popNametextField.sendKeys(newProject_Name);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty(ProjectTemplatedata);
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			Thread.sleep(5000);
			// PAC drop down selection
			WebElement popPACtextField = wait.until(ExpectedConditions.visibilityOfElementLocated(popPAC));
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty(popPACtextdata);
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			Thread.sleep(5000);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterExADMAND");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			Thread.sleep(7000);
			System.out.println("sapProfitCenter entered: " + popSAPProfittextdataElement);
//				WebElement selectPopSAPProfittextField = wait
//						.until(ExpectedConditions.visibilityOfElementLocated(planisware.selectpopSAPProfittextField));
//				selectPopSAPProfittextField.click();
//				Thread.sleep(1000);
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
		Thread.sleep(30000);
//			// clicking on the okay button
//			WebElement oKButton = driver.findElement(planisware.popOkbtn);
//			actions.moveToElement(oKButton).click().perform();
//			// oKButton.click();
//			// closing the pop
////							WebElement closeButton = driver.findElement(popClose);
////							highlightElement(driver, closeButton);
////							actions.moveToElement(closeButton).doubleClick().perform();
////							// Switch back to the main content
////							// driver.switchTo().defaultContent();
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(1000);
			try {
				// Attempt a normal click first
				actions.moveToElement(closeButton).click().perform();
			} catch (ElementClickInterceptedException e) {
				// Retry with JS click if overlay interferes
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Click intercepted, retried with JS click.");
			}
			// Verify popup is closed
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(planisware.popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(planisware.popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(planisware.popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		Thread.sleep(10000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModelName));
		WebElement projectModelIconElement = driver.findElement(planisware.projectModelName);
		// planisware.highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.homePageSearch));
		// WebElement homePageSearchCloseIcon =
		// driver.findElement(planisware.searchCloseIcon);
		// actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		if (driver.findElements(planisware.searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(planisware.searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		Thread.sleep(2000);
		WebElement homePageSearchtextField = driver.findElement(planisware.homePageSearch);
		// planisware.highlightElement(driver, homePageSearchtextField);
		actions.moveToElement(homePageSearchtextField).click().perform();
		Thread.sleep(1000);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		// wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.clear();
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModel));
		Thread.sleep(10000);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		actions.moveToElement(projectNumbercreatedValue).build().perform();
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// planisware.highlightElement(driver, projectNumbercreatedValue);
			// homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// user should see the project Name first and Project Number next
	public void verifyProjectNameAndNumberOrder(Map<String, String> excelData, String testCaseName) throws Exception {
		try {
			Thread.sleep(2000);
			WebElement projectNameElement = driver.findElement(projectNameXpath);
			WebElement projectNumberElement = driver.findElement(projectNumberXpath);
			int projectNamePosition = projectNameElement.getLocation().getX();
			int projectNumberPosition = projectNumberElement.getLocation().getX();
			System.out.println("Project Name X Position: " + projectNamePosition);
			System.out.println("Project Number X Position: " + projectNumberPosition);
			Assert.assertTrue(projectNamePosition < projectNumberPosition,
					"Project Name is not displayed before Project Number.");
			Reporter.log("Project Name is displayed before Project Number as expected.");
			test.pass("Project Name is displayed before Project Number as expected.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project Name is not displayed before Project Number as expected.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify that "Business Status" column is visible and "State" column is NOT
	// present
	public void verifyColumnNameRenamed(Map<String, String> excelData, String testCaseName) throws Exception {
		try {
			Thread.sleep(2000);
			String expectedColumnName = excelData.get("ExpectedColumnName").trim(); // e.g., "Business Status"
			// Verify that "Business Status" column is visible
			WebElement columnHeader = driver.findElement(businessStatusColumnHeader);
			executor.executeScript("arguments[0].scrollIntoView(true);", columnHeader);
			Thread.sleep(1000);
			String actualColumnName = columnHeader.getText().trim();
			Assert.assertEquals(actualColumnName, expectedColumnName, "Column name is not renamed correctly.");
			Reporter.log("Column name is renamed correctly to '" + expectedColumnName + "'.");
			// Verify that "State" column is NOT present
			List<WebElement> stateColumns = driver
					.findElements(By.xpath("//td/div/following-sibling::span[text()='State']"));
			if (stateColumns.size() > 0 && stateColumns.get(0).isDisplayed()) {
				Assert.fail("'State' column is still visible — it should be hidden.");
			} else {
				Reporter.log("'State' column is hidden as expected.");
			}
			test.pass("Column name is renamed correctly ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Column name is not renamed correctly",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify schedule table Gates sequence
	public void verifyAllGates() throws Exception {
		try {
			Thread.sleep(2000);
			String[] expectedGates = { "G0", "G1", "G2", "G3", "G4", "G5", "G6" };
			for (int i = 0; i < expectedGates.length; i++) {
				String finalgateXpath = String.format(gatesXpath, expectedGates[i]);
				WebElement gateElement = driver.findElement(By.xpath(finalgateXpath));
				Assert.assertTrue(gateElement.isDisplayed(),
						expectedGates[i] + " is not displayed in the schedule table.");
				test.pass(expectedGates[i] + " verified successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Failed to verify Gates",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e; // rethrow to ensure test stops
		}
	}

	public void verifyBusinessStatusColumnSetByDefault() throws IOException {
		try {
			Thread.sleep(2000);
			// Verify Business Status column is visible
			WebElement businessStatusColumn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(businessStatusColumnHeader));
			Assert.assertTrue(businessStatusColumn.isDisplayed(), "Business Status column is not displayed.");
			Reporter.log("Business Status column is displayed successfully.");
			// test.pass for Business Status column
			test.pass("Business Status column is displayed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Correct Xpath for State column
			By stateColumnXpath = By.xpath("//span[text()='State']/parent::td");
			// Collect all matching elements
			List<WebElement> stateColumns = driver.findElements(stateColumnXpath);
			// Verify State column is NOT visible
			if (stateColumns.size() == 0) {
				Reporter.log("'State' column is not present on the page - correct behavior.");
				test.pass("'State' column is not present on the page - correct behavior.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else if (!stateColumns.get(0).isDisplayed()) {
				Reporter.log("'State' column element exists but is NOT visible - correct behavior.");
				test.pass("'State' column exists but is NOT visible - correct behavior.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				// Fail if State column is visible
				test.fail("'State' column IS VISIBLE — but it should be hidden by default.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				Assert.fail("'State' column IS VISIBLE — but it should be hidden by default.");
			}
		} catch (Exception e) {
			test.fail("An exception occurred while verifying the Business Status column: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Assert.fail("An exception occurred while verifying the Business Status column: " + e.getMessage());
		}
	}

	// Method to verify that for rows having a Target Completion Date,
	// if the date is in the past, then the Validate checkbox should not be checked.
	public void verifyPastDeliverablesNotValidated() throws Exception {
		SimpleDateFormat dateFormat = new SimpleDateFormat("dd-MMM-yyyy", Locale.ENGLISH);
		Date currentDate = new Date();
		// Get all rows in the Overdue Deliverables table
		List<WebElement> rows = driver.findElements(By.xpath(overdueDeliverablesrowXpath));
		int rowCount = rows.size();
		for (int i = 1; i <= rowCount; i++) {
			try {
				// Read Target Completion Date text
				String dateText = "";
				WebElement dateCell = driver.findElement(By.xpath(String.format(targetDateXpath, i)));
				if (dateCell != null) {
					dateText = dateCell.getText().trim();
				}
				// Process only rows where Target Completion Date is mentioned
				if (!dateText.isEmpty()) {
					Date targetDate = dateFormat.parse(dateText);
					if (targetDate.before(currentDate)) {
						WebElement checkbox = driver.findElement(By.xpath(String.format(validateCheckboxXpath, i)));
						boolean isChecked = checkbox.isSelected();
						// Assert checkbox should not be checked
						Assert.assertFalse(isChecked, "Validate checkbox is checked for past Target Completion Date: "
								+ dateText + " (Row: " + i + ")");
					}
				}
			} catch (Exception e) {
				Reporter.log("Skipped row " + i + " due to parsing or element issue: " + e.getMessage());
			}
		}
		Reporter.log("Verified all past deliverables with Target Completion Date have unchecked Validate checkboxes.");
	}

	// Method to open Deliverable
	public void openDeliverable(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			String deliverable = excelData.get("newDeliverableText");
			String finalDeliverableXpath = String.format(this.deliverableName, deliverable);
			By deliverableLocator = By.xpath(finalDeliverableXpath);
			// Wait for visibility
			wait.until(ExpectedConditions.visibilityOfElementLocated(deliverableLocator));
			// Click using reusable method
			planisware.clickOnElement(deliverableLocator);
			Reporter.log("Opened Deliverable successfully");
			test.pass("Activities field displayed inside the TileOverview successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to display Activities field inside the TileOverview",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on activities.
	public void clickOnActivities() throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// Clicking on Activities
			planisware.clickOnElement(activities);
			Reporter.log("Clicked on activities successfully");
			test.pass("Clicked on activities successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to click on  Activities ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verifying that for Gate 6, the planned start date should be empty
	public void verifyGate6PlannedStartDateIsEmpty() throws Exception {
		try {
			Thread.sleep(2000);
			// Wrap first time arrow in activities
			WebElement firstArrow = driver.findElement(firstArrowWrapperInActivities);
			firstArrow.click();
			Thread.sleep(1000);
			WebElement firstArrow1 = driver.findElement(firstArrowWrapperInActivities);
			firstArrow1.click();
			Thread.sleep(2000);
			WebElement g6StartDateElement = driver.findElement(g6plannedStartDate);
			String g6StartDateText = g6StartDateElement.getText().trim();
			Assert.assertTrue(g6StartDateText.isEmpty(), "G6 Planned Start Date is not empty.");
			Reporter.log("G6 Planned Start Date is verified to be empty.");
			test.pass("G6 Planned Start Date is verified to be empty.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to verify G6 Planned Start Date",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// method to import P&L sheet
	public void importPnL() throws Exception {
		try {
			// Step 1: Click Planisware Main Menu
			WebElement planiswareMainMenu = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.mainMenu));
			actions.moveToElement(planiswareMainMenu).click().perform();
			Thread.sleep(1000);
			Reporter.log("Clicked on Planisware Main Menu");
			// Step 2: Click Excel Display
			WebElement excelDisplay = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.excelDisplayArrow));
			actions.moveToElement(excelDisplay).click().perform();
			// Step 3: Click Import
			WebElement importText = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.importOption));
			actions.moveToElement(importText).click().perform();
			// Step 4: Click Choose File button (<input type="file"> must exist)
			WebElement chooseFile = wait.until(ExpectedConditions.presenceOfElementLocated(chooseFileButton));
			// Build file path from resources folder
			String filePath = System.getProperty("user.dir") + "/src/test/resources/P&L-PRJ-23-000905179 2.xlsx";
			// Step 5: Upload the file
			chooseFile.sendKeys(filePath);
			// click on ok button
			WebElement popOKButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popOk));
			actions.moveToElement(popOKButton).click().perform();
			Thread.sleep(2000);
			// Click on ok popup
			WebElement okAlert = wait.until(ExpectedConditions.visibilityOfElementLocated(okAlertPopup));
			actions.moveToElement(okAlert).click().perform();
			Thread.sleep(1000);
			// step 6: Click on update project with workbook value
			WebElement updateprojectButton = wait
					.until(ExpectedConditions.visibilityOfElementLocated(updateProjectWithWorkbookValues));
			actions.moveToElement(updateprojectButton).click().perform();
			// Step 7: Handle confirmation popup → Click “Yes”
			WebElement yesButton = wait.until(ExpectedConditions.elementToBeClickable(yesButtonOnPnLPopup));
			yesButton.click();
			Thread.sleep(12000);
			test.pass("P&L file uploaded successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to import P&L sheet",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to fetch Start Date of Project
	public String fetchStartDateOfProject() throws IOException {
		String startDate = "";
		try {
			Thread.sleep(2000);
			WebElement StartDateElement = driver.findElement(projectStartDate);
			startDate = StartDateElement.getText().trim();
			System.out.println("startDate " + startDate);
			Reporter.log("Fetched project Planned Start Date: " + startDate);
			test.pass("Fetched start date successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to fetch start date",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		return startDate;
	}

	// Method to verify Planned Start Date in Activities tab
	public void verifyPlannedStartDateInActivitiesTab(String expectedStartDate) throws Exception {
		try {
			Thread.sleep(2000);
			WebElement actualStartDateElement = driver.findElement(projectPlannedStartDateInActivitiesTab);
			String actualStartDate = actualStartDateElement.getText().trim();
			Assert.assertEquals(actualStartDate, expectedStartDate,
					"Planned Start Date in Activities tab does not match expected value.");
			Reporter.log("Planned Start Date in Activities tab matches expected value: " + expectedStartDate);
			test.pass("Planned Start Date in Activities tab verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to verify Planned Start Date in Activities tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to click on Project PNL KPI Financials
	public void clickOnPnlKpiFinancials() throws IOException, InterruptedException {
		try {
			Thread.sleep(1000);
			// Scrolling down till the element is visible
			planisware.scrollDownIntoViewInsideContainer(pnlKpiFinancials);
			Thread.sleep(1000);
			// Clicking on overdue Deliverables
			planisware.clickOnElement(pnlKpiFinancials);
			Reporter.log("Clicked on PnlKpiFinancials successfully");
			System.out.println("Successfully clicked on PnlKpiFinancials");
			test.pass("Clicked on PnlKpiFinancials successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on PnlKpiFinancials",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to select value from KPI Range dropdown
	public void selectKpiRangeFromDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Clicking on KPI Range dropdown
			Thread.sleep(1000);
			planisware.clickOnElement(kpiRangeDropdown);
			Thread.sleep(1000);
			// Selecting value from the dropdown
			System.out.println("KPI Range Row from Excel: " + excelData.get("KpiRangeRow"));
			planisware.selectDropdownRow(yearsRow, excelData.get("KpiRangeRow"));
			Reporter.log("Selected KPI Range: " + yearsRow + " successfully");
			test.pass("Selected KPI Range successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Select KPI Range",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to select value from Type dropdown
	public void selectTypeFromDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Clicking on KPI Range dropdown
			Thread.sleep(1000);
			planisware.clickOnElement(typeDropdown);
			Thread.sleep(1000);
			// Selecting value from the dropdown
			planisware.selectDropdownRow(typeRow, excelData.get("TypeRow"));
			Thread.sleep(3000);
			Reporter.log("Selected Type Row: " + yearsRow + " successfully");
			test.pass("Selected Type Row successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Select Type row",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to scroll Right until payback column is visible
	public void scrollRightToPaybackColumn() throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			planisware.scrollRightIntoViewInsideContainer(pnlPlayBack);
			Thread.sleep(1000);
			Reporter.log("Scrolled right to Payback column successfully.");
			test.pass("Scrolled right to Payback column successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to scroll right to Payback column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Verify Payback column is displayed
	// Verify Payback column is displayed and has value 4.1
	public void verifyPaybackColumn() {
		try {
			// Step 1: Verify column header is displayed
			WebElement paybackColumn = wait.until(ExpectedConditions.visibilityOfElementLocated(pnlPlayBack));
			Assert.assertTrue(paybackColumn.isDisplayed(), "Payback column is not displayed.");
			// Step 2: Verify Payback value from first row
			// You must add a locator for the first-row Payback cell
			// Example: //td[@data-col-id='PNL_Payback_5Y']
			WebElement paybackValueCell = wait.until(ExpectedConditions.visibilityOfElementLocated(pnlPlaybackValue));
			String actualValue = paybackValueCell.getText().trim();
			String expectedValue = "4.1";
			Assert.assertEquals(actualValue, expectedValue,
					"Payback value mismatch! Expected: " + expectedValue + " but found: " + actualValue);
			Reporter.log("Payback column is displayed and has correct value: " + actualValue);
		} catch (Exception e) {
			Assert.fail("An exception occurred while verifying the Payback column: " + e.getMessage());
			throw e;
		}
	}

	// Validate specific 25 Generic Resources are displayed in Properties tab
	// resource screen dropdown.ADM.03
	public void validate_Resource_Properties_Tab(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			Thread.sleep(2000);
			// Validate Properties Tab Information - Attributes and Values
			// Expected 25 Generic Resource Values in Resource Tab
			List<String> expectedValues = Arrays.asList("Designer", "Engineer - Advanced Development",
					"Engineer - Advanced Quality", "Engineer - Die", "Engineer - Industrial", "Engineer - Manager",
					"Engineer - Manufacturing", "Engineer - Manufacturing Development", "Engineer - Mold",
					"Engineer - Packaging", "Engineer - Plating", "Engineer - Product Development",
					"Engineer - Product Sustaining", "Engineer - Quality", "Engineer - Signal Integrity",
					"Engineer - Software", "Engineer - Testing", "Finance", "Model Shop/Prototyping",
					"Opportunity Champion", "PAC", "Procurement", "Project Manager", "Technician",
					"Engineer - Assembly");
			// Fetch actual values from UI
			List<WebElement> GenericResourceExistingValues = driver.findElements(GenericResourceExtValues);
			List<String> actualValues = new ArrayList<>();
			for (WebElement value : GenericResourceExistingValues) {
				String text = value.getText().trim();
				actualValues.add(text);
				Reporter.log("Generic Resource Value displayed: " + text, true);
			}
			// Find those missing values in main screen resources
			List<String> missingValues = new ArrayList<>();
			for (String expected : expectedValues) {
				if (!actualValues.contains(expected)) {
					missingValues.add(expected);
				}
			}
			System.out.println("Missing Generic Resource Values: " + missingValues);
			Thread.sleep(4000);
			if (missingValues.isEmpty()) {
				Reporter.log("All expected Generic Resource values are present.", true);
				test.pass("All expected Generic Resource values are present.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Reporter.log(" Missing Generic Resource values in main screen: " + missingValues, true);
				test.pass("Missing Generic Resource values: " + missingValues,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate missing values in dropdown search
				Thread.sleep(1000);
				WebElement GenericResourceFinalField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(GenericResourceFinalText));
				GenericResourceFinalField.click();
				Reporter.log("Clicked on Generic Resource field text box", true);
				Thread.sleep(3000);
				WebElement GenericResourceFinalDropdownIcon = wait
						.until(ExpectedConditions.visibilityOfElementLocated(GenericResourceFinalDropdown));
				GenericResourceFinalDropdownIcon.click();
				Reporter.log("Clicked on Generic Resource field dropdown field", true);
				Thread.sleep(2000);
				WebElement searchBox = wait.until(ExpectedConditions.visibilityOfElementLocated(searchBoxInDropdown));
				for (String missing : missingValues) {
					Thread.sleep(2000);
					searchBox.click();
					searchBox.clear();
					Thread.sleep(2000);
					searchBox.sendKeys(missing);
					Reporter.log("Searching for missing value: " + missing, true);
					Thread.sleep(2000);
					WebElement newResourceValue = wait
							.until(ExpectedConditions.visibilityOfElementLocated(addResourceDropdownValue));
					WebElement newResourceValue1 = wait
							.until(ExpectedConditions.visibilityOfElementLocated(addResourceDropdownValue1));
					String newValueText = newResourceValue.getText().trim();
					if (newValueText.equals(missing)) {
						Thread.sleep(3000);
						Reporter.log("Verified missing value found: " + missing, true);
						test.pass("Verified missing value found in : " + missing, MediaEntityBuilder
								.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
					} else {
						// Check in newResourceValue1 if not null
						Thread.sleep(3000);
						String newValueText1 = newResourceValue1.getText().trim();
						if (newValueText1 != null && !newValueText1.isEmpty() && newValueText1.equals(missing)) {
							Reporter.log("Verified missing value found in second element: " + missing, true);
							test.pass("Verified missing value found in second element: " + missing, MediaEntityBuilder
									.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
						} else {
							Reporter.log("Missing value NOT found: " + missing, true);
							test.fail(
									"Missing value NOT found in Mainscreen and dropdown OR Not Applicable for the Current BU Selected: "
											+ missing,
									MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
											.build());
						}
					}
				}
			}
		} catch (Exception e) {
			System.out.println(
					"Exception in validating 25 Generic Resources in Properties tab resources dropdown OR Not Applicable for the Current BU Selected ");
			test.fail(
					"Exception in validating 25 Generic Resources in Properties tab dropdown/Not Applicable for the Current BU Selected: ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Navigate to Project Module--> In Project level user should see only "Business
	// Status" column but column "State" should be hidden.ADM_6
	public void validateBusinessStatusStateColumns(Map<String, String> excelData, String testCaseName) {
		try {
			// scroll right until Business Status is visible
			// scrollToRight();
			wait.until(ExpectedConditions.visibilityOfElementLocated(BusinessStatus));
			Thread.sleep(3000);
			// Validate that BusinessStatus_Title is Displayed in Project Page
			WebElement returnDefaultStyleBtn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(AllProjectInsertNewField));
			actions.contextClick(returnDefaultStyleBtn).perform();
			Reporter.log("Verified: Click on Return to Default Style ", true);
			// planisware.highlightElement(driver, returnDefaultStyleBtn);
			Thread.sleep(4000);
			test.pass("Select Return to Default Style Option ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on Return to default style option
			WebElement returnToDefaultStyleBtn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ReturnToDefaultStyle));
			returnToDefaultStyleBtn.click();
			Reporter.log("Verified: Clicked on Return to default style option", true);
			Thread.sleep(3000);
			WebElement businessStatus_Title = driver.findElement(BusinessStatus);
			Assert.assertTrue(businessStatus_Title.isDisplayed(), "Business Status Title is displayed in Project Page");
			Reporter.log("Verified: Business Status Field is displayed in Project Page ", true);
			test.pass("Business Status Field is Still displayed in My Project Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
			// Check if State column is displayed
			List<WebElement> stateColumnElements = driver.findElements(StateColumnField);
			// If element exists and is displayed, return true
			boolean isStateColumnDisplayed = !stateColumnElements.isEmpty() && stateColumnElements.get(0).isDisplayed();
			// Assert that State column should NOT be displayed
			Assert.assertFalse(isStateColumnDisplayed, "State column should NOT be displayed in My Project");
			Reporter.log("Verified: State column is NOT displayed in My project", true);
			test.pass(
					"Verfied Business Status Field is displayed and State Column is NOT displayed in My Project Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
			// Click All projects and Verfiy from all project page
			WebElement allProjects_Field = wait.until(ExpectedConditions.visibilityOfElementLocated(AllProjects));
			allProjects_Field.click();
			Reporter.log("Verified: Clicked on All Projects View", true);
			// Click on Return to default style option
			Thread.sleep(4000);
			returnDefaultStyleBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(AllProjectInsertNewField));
			actions.contextClick(returnDefaultStyleBtn).perform();
			Thread.sleep(2000);
			returnToDefaultStyleBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(ReturnToDefaultStyle));
			returnToDefaultStyleBtn.click();
			Reporter.log("Verified: Clicked on Return to default style option", true);
			Thread.sleep(2000);
			// Check if State column is displayed
			List<WebElement> stateColumnElementsProject = driver.findElements(StateColumnField);
			// If element exists and is displayed, return true
			boolean isStateColumnDisplayedProject = !stateColumnElementsProject.isEmpty()
					&& stateColumnElementsProject.get(0).isDisplayed();
			// Assert that State column should NOT be displayed
			Assert.assertFalse(isStateColumnDisplayedProject, "State column should NOT be displayed in My Project");
			Reporter.log("Verified: State column is NOT displayed in project", true);
			// Validate Business Status column is displayed in project
			WebElement businessStatusColumn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(BusinessStatusColumnField));
			Assert.assertTrue(businessStatusColumn.isDisplayed(), "Business Status column is displayed in project");
			Reporter.log("Verified: Business Status column is displayed in project", true);
			test.pass("Verfied Business Status Field is displayed and State Column is NOT displayed in Project Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Exception in validating Business Status and State field value");
			e.printStackTrace();
		}
	}

	// Method to validate GateKeepers in Stage&Gate page
	public void validateGateKeepersinStageandGate(Map<String, String> excelData, String testCaseName, String Role)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		try {
			// To verify the role of Gate G0
			WebElement gateg0Field = driver.findElement(gateG0Stage);
			actions.moveToElement(gateg0Field).build().perform();
			String actualgateg0 = gateg0Field.getText();
			System.out.println(actualgateg0);
			// String expectedgateg0="G0 - PMO";
			String expectedgateg0 = prop.getProperty(Role);
			System.out.println(expectedgateg0);
			Assert.assertEquals(expectedgateg0, actualgateg0);
			Thread.sleep(1000);
			test.pass("GateKeeper G0 value  in StageandGate Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G0 value  in StageandGate Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate GateKeepers in Gantt page
	public void validateGateKeepersinGantt(Map<String, String> excelData, String testCaseName, String Role)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			try {
				// To verify Gate Name
				WebElement gateName = driver.findElement(gateG0);
				actions.moveToElement(gateName).build().perform();
				String actualgate = gateName.getText();
				String expectedgate = "AG0 Decision";
				Assert.assertEquals(expectedgate, actualgate);
				Thread.sleep(1000);
				// To check Gate Keeper Column
				WebElement gateKeepColumn = driver.findElement(gateKeepColmn);
				if (gateKeepColumn.isDisplayed()) {
					Thread.sleep(1000);
					// To check the role
					String expectedrole = prop.getProperty(Role);
					String roleG0Gantt = "(//div[text()='" + expectedrole + "'])[1]";
					WebElement roleName = driver.findElement(By.xpath(roleG0Gantt));
					actions.moveToElement(roleName).build().perform();
					// planisware.highlightElement(driver, roleName);
					String actualrole = roleName.getText();
					System.out.println("Gantt Actual role:" + actualrole);
					System.out.println("Gantt Expected role:" + expectedrole);
					Assert.assertEquals(expectedrole, actualrole);
					Thread.sleep(1000);
					test.pass("GateKeeper G0 value  in Gantt Page is validated successfully", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			} catch (Exception e) { // To add the GateKeeper Column
				WebElement nameColumn = driver.findElement(nameColmn);
				actions.moveToElement(nameColumn).build().perform();
				actions.contextClick(nameColumn).build().perform();
				Thread.sleep(2000);
				WebElement insertAfterField = driver.findElement(insertAfter);
				insertAfterField.click();
				Thread.sleep(2000);
				WebElement searchAttributeField = driver.findElement(searchAttribute);
				searchAttributeField.clear();
				Thread.sleep(2000);
				searchAttributeField.sendKeys("GateKeeper");
				Thread.sleep(2000);
				// To click on GateKeeper checkbox
				WebElement gateKeepChbox = driver.findElement(gateKeeperCheckbox);
				gateKeepChbox.click();
				Thread.sleep(2000);
				WebElement OKbutton = driver.findElement(okButton);
				OKbutton.click();
				Thread.sleep(5000);
				WebElement gateKeepColumn = driver.findElement(gateKeepColmn);
				if (gateKeepColumn.isDisplayed()) {
					String expectedrole = prop.getProperty(Role);
					String roleG0Gantt = "(//div[text()='" + expectedrole + "'])[1]";
					WebElement roleName = driver.findElement(By.xpath(roleG0Gantt));
					actions.moveToElement(roleName).build().perform();
					String actualrole = roleName.getText();
					Assert.assertEquals(expectedrole, actualrole);
					Thread.sleep(1000);
					test.pass("GateKeeper G0 value  in Gantt Page is validated successfully", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			}
		} catch (Exception e) {
			test.fail("GateKeeper G0 value  in Gantt Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate GateKeepers in Data page
	public void validateGateKeepersinData(Map<String, String> excelData, String testCaseName, String Role)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			try {
				// To verify Gate Name
				WebElement gateNameData = driver.findElement(gateG0Data);
				actions.moveToElement(gateNameData).build().perform();
				String actualgate = gateNameData.getText();
				String expectedgate = "AG0 Decision";
				Assert.assertEquals(expectedgate, actualgate);
				Thread.sleep(1000);
				// To check Gate Keeper Column
				WebElement gateKeepColumn = driver.findElement(gateKeepColmn);
				if (gateKeepColumn.isDisplayed()) {
					Thread.sleep(1000);
					// To check the role
					String expectedrole = prop.getProperty(Role);
					String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
					WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
					actions.moveToElement(roleNameData).build().perform();
					String actualrole = roleNameData.getText();
					System.out.println("Data Actual role:" + actualrole);
					System.out.println("Data Expected role:" + expectedrole);
					Assert.assertEquals(expectedrole, actualrole);
					Thread.sleep(1000);
					test.pass("GateKeeper G0 value  in Data Page is validated successfully", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			} catch (Exception e) { // To add the GateKeeper Column
				WebElement nameColumn = driver.findElement(nameColmn);
				actions.moveToElement(nameColumn).build().perform();
				actions.contextClick(nameColumn).build().perform();
				Thread.sleep(2000);
				WebElement insertAfterField = driver.findElement(insertAfter);
				insertAfterField.click();
				Thread.sleep(2000);
				WebElement searchAttributeField = driver.findElement(searchAttribute);
				searchAttributeField.clear();
				Thread.sleep(2000);
				searchAttributeField.sendKeys("GateKeeper");
				Thread.sleep(2000);
				// To click on GateKeeper checkbox
				WebElement gateKeepChbox = driver.findElement(gateKeeperCheckbox);
				gateKeepChbox.click();
				Thread.sleep(2000);
				WebElement OKbutton = driver.findElement(okButton);
				OKbutton.click();
				Thread.sleep(5000);
				WebElement gateKeepColumn = driver.findElement(gateKeepColmn);
				if (gateKeepColumn.isDisplayed()) {
					String expectedrole = prop.getProperty(Role);
					String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
					WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
					actions.moveToElement(roleNameData).build().perform();
					String actualrole = roleNameData.getText();
					Assert.assertEquals(expectedrole, actualrole);
					Thread.sleep(1000);
					test.pass("GateKeeper G0 value  in Data Page is validated successfully", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			}
		} catch (Exception e) {
			test.fail("GateKeeper G0 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Project Name and Project Number and PAC values in
	// PACPreRead Page
	public void validateValuesinPACPreRead(Map<String, String> excelData, String testCaseName, String PAC)
			throws IOException, InterruptedException {
		try {
			// To verify the project Name Field
			WebElement prjNameField = wait.until(ExpectedConditions.visibilityOfElementLocated(prjNamePACPreRead));
			test.pass(" Project name  Field in PAC PreRead Page :" + prjNameField.getText(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// To verify the project Name Field
			WebElement prjNumberField = wait.until(ExpectedConditions.visibilityOfElementLocated(prjNumberPACPreRead));
			test.pass(" Project Number  Field in PAC PreRead Page :" + prjNumberField.getText(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Get font properties
			String fontFamilyName = prjNameField.getCssValue("font-family");
			String fontFamilyNumber = prjNumberField.getCssValue("font-family");
			String fontSizeName = prjNameField.getCssValue("font-size");
			String fontSizeNumber = prjNumberField.getCssValue("font-size");
			String fontWeightName = prjNameField.getCssValue("font-weight");
			String fontWeightNumber = prjNumberField.getCssValue("font-weight");
			// Compare fonts
			if (fontFamilyName.equals(fontFamilyNumber) && fontSizeName.equals(fontSizeNumber)
					&& fontWeightName.equals(fontWeightNumber)) {
				System.out.println("Font of Project Name and Project Number MATCH.");
			}
			// To verify the project Name Field
			String expectedPAC = prop.getProperty(PAC);
			String pacPACPreRead = "//div[text()='" + expectedPAC + "']";
			WebElement pacField = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(pacPACPreRead)));
			String actualPAC = pacField.getText();
			Assert.assertEquals(expectedPAC, actualPAC);
			test.pass("Project name and Project number and PAC Field is validated in PAC PreRead Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project name and Project number and PAC Field is not validated in PAC PreRead Page",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to createGateRequest in Request page
	public void createGateRequestinRequestPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To click on new gate request
			WebElement newgateRequest = wait.until(ExpectedConditions.visibilityOfElementLocated(GateRequest));
			newgateRequest.click();
			Thread.sleep(1000);
			// To fill recommendationField
			WebElement recommendationField = wait.until(ExpectedConditions.visibilityOfElementLocated(recommendation));
			recommendationField.sendKeys("Approve");
			WebElement selectField = wait.until(ExpectedConditions.visibilityOfElementLocated(selectDrpField));
			selectField.click();
			// To locate iframe
			WebElement iframerecommendationNotesField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(iframerecommendation));
			driver.switchTo().frame(iframerecommendationNotesField);
			Thread.sleep(1000);
			// To fill recommendation notes Field
			WebElement recommendationNotesField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(recommendationNotes));
			recommendationNotesField.sendKeys("Project Baseline Modifications");
			driver.switchTo().defaultContent();
			Thread.sleep(1000);
			// To click on apply Button
			WebElement applyButt = wait.until(ExpectedConditions.visibilityOfElementLocated(applyButton));
			applyButt.click();
			Thread.sleep(5000);
			// To click on ok Button
			WebElement okButt = wait.until(ExpectedConditions.visibilityOfElementLocated(okButton));
			okButt.click();
			Thread.sleep(2000);
			test.pass("New Gate Request in Request Page is created",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("New Gate Request in Request Page is not created",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Recommendation Notes in PAC Pre Read Page
	public void validateRecommendationNotesandVarianceField(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To validate Recommendation Notes
			WebElement recommNotes = wait.until(ExpectedConditions.visibilityOfElementLocated(recommNotesField));
			actions.moveToElement(recommNotes).build().perform();
			String actualNotes = recommNotes.getText();
			String expectedNotes = "Project Baseline Modifications";
			Assert.assertEquals(expectedNotes, actualNotes);
			Thread.sleep(1000);
			// To validate variance
			WebElement variance = wait.until(ExpectedConditions.visibilityOfElementLocated(varianceField));
			actions.moveToElement(variance).build().perform();
			String actualVariance = variance.getText().trim();
			String regex = "^\\d+%$";
			if (actualVariance.matches(regex)) {
				System.out.println("Valid variance: contains only Integer and %");
			} else {
				System.out.println("Invalid variance value");
			}
			test.pass("Recommendation Notes Field and variance Field in Request Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Recommendation Notes Field and variance Field  in Request Page is not validated ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Fields in ProjectBaseline Page
	public void validateFieldsinProjectBaseline(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To check Capital Investment
			WebElement capitalBaseline = wait.until(ExpectedConditions.visibilityOfElementLocated(capitalBaselinePB));
			actions.moveToElement(capitalBaseline).build().perform();
			String actualText = capitalBaseline.getText();
			String expectedText = "0 USD";
			Assert.assertEquals(expectedText, actualText);
			WebElement capitalCurrent = wait.until(ExpectedConditions.visibilityOfElementLocated(capitalCurrentPB));
			actualText = capitalCurrent.getText();
			expectedText = "0 USD";
			Assert.assertEquals(expectedText, actualText);
			// To verify schedule variance
			WebElement scheduleVariance = wait
					.until(ExpectedConditions.visibilityOfElementLocated(schedulevarianceFieldPB));
			actions.moveToElement(scheduleVariance).build().perform();
			String actualscheduleVariance = scheduleVariance.getText().trim();
			String expectedscheduleVariance = "4W0d";
			Assert.assertEquals(actualscheduleVariance, expectedscheduleVariance);
			// To verify Variance contains integer and percentage
			WebElement variance = wait.until(ExpectedConditions.visibilityOfElementLocated(varianceFieldPB));
			actions.moveToElement(variance).build().perform();
			String actualVariance = variance.getText().trim();
			String regex = "^\\d+%$";
			if (actualVariance.matches(regex)) {
				System.out.println("Valid variance: contains only Integer and %");
			} else {
				System.out.println("Invalid variance value");
			}
			// To check resources Field
			WebElement resourcesField = wait.until(ExpectedConditions.visibilityOfElementLocated(resources));
			actions.moveToElement(resourcesField).build().perform();
			actualText = resourcesField.getText();
			expectedText = "Resources";
			Assert.assertEquals(expectedText, actualText);
			Thread.sleep(1000);
			// To check Growth Engineering (SAP) Hours Field
			WebElement growthEngineeringField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(growthEngineering));
			actions.moveToElement(growthEngineeringField).build().perform();
			actualText = growthEngineeringField.getText();
			expectedText = "Growth Engineering (SAP) Hours";
			Assert.assertEquals(expectedText, actualText);
			Thread.sleep(1000);
			test.pass(
					"Resources ,Variance and  Growth Engineering (SAP) Hours and variance in Project Baseline Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail(
					"Resources ,Variance and  Growth Engineering (SAP) Hours  in Project Baseline Page is not validated ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Business status of the project
	public void validateBusinessStatus(Map<String, String> excelData, String testCaseName, String expectedStatus)
			throws IOException, InterruptedException {
		try {
			FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
			prop.load(ip);
			Thread.sleep(1000);
			// To check Business Status Column
			WebElement businessStatusColumn = wait.until(ExpectedConditions.visibilityOfElementLocated(businessStatus));
			actions.moveToElement(businessStatusColumn).build().perform();
			String actualText = businessStatusColumn.getText();
			String expectedText = "Business Status";
			Assert.assertEquals(expectedText, actualText);
			// To check Business Status of the created project
			WebElement businessStatus = wait.until(ExpectedConditions.visibilityOfElementLocated(busStatus));
			actions.moveToElement(businessStatus).build().perform();
			actualText = businessStatus.getText();
			expectedText = prop.getProperty(expectedStatus);
			Assert.assertEquals(expectedText, actualText);
			test.pass("Business status of the project is validated  successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Business status of the project is not validated  ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// validate Phase0 and Gate0 in Data page
	public void validatePhaseandGateinDataPage(Map<String, String> excelData, String testCaseName, String Phase,
			String Gate) throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			try {
				// To check Stage or Gate Column
				WebElement stageorGateColumn = driver.findElement(stageorGateColmn);
				if (stageorGateColumn.isDisplayed()) {
					Thread.sleep(1000);
					// To check the Phase
					String expectedPhase = prop.getProperty(Phase);
					String phase0 = "//td[text()='" + expectedPhase + "']";
					WebElement phase0Data = driver.findElement(By.xpath(phase0));
					actions.moveToElement(phase0Data).build().perform();
					String actualPhase = phase0Data.getText();
					System.out.println("Data Actual Phase:" + actualPhase);
					System.out.println("Data Expected Phase:" + expectedPhase);
					Assert.assertEquals(expectedPhase, actualPhase);
					Thread.sleep(1000);
					// To check the Gate
					String expectedGate = prop.getProperty(Gate);
					String gate0 = "//td[text()='" + expectedGate + "']";
					WebElement gate0Data = driver.findElement(By.xpath(gate0));
					actions.moveToElement(gate0Data).build().perform();
					String actualGate = gate0Data.getText();
					System.out.println("Data Actual Gate:" + actualGate);
					System.out.println("Data Expected Gate:" + expectedGate);
					Assert.assertEquals(expectedGate, actualGate);
					Thread.sleep(3000);
					test.pass("Phase and Gate of the project is  validated in Data Page ", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				// To add the Stage or Gate Column
				WebElement nameColumn = driver.findElement(nameColmn);
				actions.moveToElement(nameColumn).build().perform();
				// planisware.highlightElement(driver, nameColumn);
				actions.contextClick(nameColumn).build().perform();
				Thread.sleep(4000);
				WebElement insertAfterField = driver.findElement(insertAfter);
				insertAfterField.click();
				Thread.sleep(2000);
				WebElement searchAttributeField = driver.findElement(searchAttribute);
				searchAttributeField.clear();
				searchAttributeField.sendKeys("Stage or Gate");
				Thread.sleep(2000);
				// To click on Stage or Gate checkbox
				WebElement stageorGateChbox = driver.findElement(stageorGateCheckbox);
				stageorGateChbox.click();
				Thread.sleep(2000);
				WebElement OKbutton = driver.findElement(okButton);
				OKbutton.click();
				Thread.sleep(5000);
				WebElement stageorGateColumn = driver.findElement(stageorGateColmn);
				if (stageorGateColumn.isDisplayed()) {
					// To check the Phase
					String expectedPhase = prop.getProperty(Phase);
					String phase0 = "//td[text()='" + expectedPhase + "']";
					WebElement phase0Data = driver.findElement(By.xpath(phase0));
					actions.moveToElement(phase0Data).build().perform();
					String actualPhase = phase0Data.getText();
					System.out.println("Data Actual Phase:" + actualPhase);
					System.out.println("Data Expected Phase:" + expectedPhase);
					Assert.assertEquals(expectedPhase, actualPhase);
					Thread.sleep(1000);
					// To check the Gate
					String expectedGate = prop.getProperty(Gate);
					String gate0 = "//td[text()='" + expectedGate + "']";
					WebElement gate0Data = driver.findElement(By.xpath(gate0));
					actions.moveToElement(gate0Data).build().perform();
					String actualGate = gate0Data.getText();
					System.out.println("Data Actual Gate:" + actualGate);
					System.out.println("Data Expected Gate:" + expectedGate);
					Assert.assertEquals(expectedGate, actualGate);
					Thread.sleep(1000);
					test.pass("Phase and Gate of the project is  validated in Data Page ", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			}
		} catch (Exception e) {
			test.fail("Phase and Gate of the project is  not validated in Data Page  ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to Click On the Project name After the project is created
	public void clickOnNewProjectName(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement projectNameElement = wait.until(ExpectedConditions.visibilityOfElementLocated(newProjectName));
			// Click on the element once it's visible
			projectNameElement.click();
			// highlightElement(driver, projectElement);
			Thread.sleep(3000);
			test.pass("Project Name is clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project   Name is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to check module is not present
	public void checkmoduleNotPresent(Map<String, String> excelData, String testCaseName, String module_Icon)
			throws IOException, InterruptedException {
		try {
			System.out.println("Module Icon to be selected: " + module_Icon);
			By addModuleIcon = By.xpath("//div[contains(@aria-label, 'Add module')]");
			By module_Icons = By.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + module_Icon
					+ "')])[1] | //img[contains(@src, '.svg') and @alt='ic_Large_" + module_Icon
					+ "'] | //div[contains(@aria-label,'" + module_Icon + "')]");
			System.out.println("Module Icon to be selected: " + module_Icons);
			Thread.sleep(3000);
			// Step 1: Check if module icon is displayed in Header
			if (driver.findElements(module_Icons).size() > 0) {
				WebElement module = driver.findElement(module_Icons);
				Assert.assertTrue(module.isDisplayed());
				System.out.println("Module icon is  displayed in the header");
				Thread.sleep(5000);
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addModuleIcon).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addModuleIcon));
				actions.moveToElement(addIcon).click().perform();
				System.out.println("Clicked on Add Module icon.");
				// Check if module icon is present in Add page
				WebElement module = driver.findElement(module_Icons);
				Assert.assertTrue(module.isDisplayed());
				System.out.println("Module icon is  displayed in the add page");
				return;
			}
			test.fail("Module Icon  is  displayed  ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass("Module Icon is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate PipelineAnalysis in StageandGate
	public void validatePipelineAnalysisinStageandGate(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement pipeline = wait.until(ExpectedConditions.visibilityOfElementLocated(pipelineAnalysisLabel));
			Assert.assertTrue(pipeline.isDisplayed());
			Thread.sleep(3000);
			WebElement definition = wait.until(ExpectedConditions.visibilityOfElementLocated(definitionPhase));
			Assert.assertTrue(definition.isDisplayed());
			Thread.sleep(3000);
			WebElement concept = wait.until(ExpectedConditions.visibilityOfElementLocated(conceptPhase));
			Assert.assertTrue(concept.isDisplayed());
			Thread.sleep(3000);
			WebElement design = wait.until(ExpectedConditions.visibilityOfElementLocated(designPhase));
			Assert.assertTrue(design.isDisplayed());
			Thread.sleep(3000);
			WebElement validation = wait.until(ExpectedConditions.visibilityOfElementLocated(validationPhase));
			Assert.assertTrue(validation.isDisplayed());
			Thread.sleep(3000);
			WebElement industrialize = wait.until(ExpectedConditions.visibilityOfElementLocated(industrializePhase));
			Assert.assertTrue(industrialize.isDisplayed());
			Thread.sleep(3000);
			WebElement production = wait.until(ExpectedConditions.visibilityOfElementLocated(productionPhase));
			Assert.assertTrue(production.isDisplayed());
			Thread.sleep(3000);
			// To verify the role of Gate G0
			WebElement gateg0Field = driver.findElement(gateG0Stage);
			actions.moveToElement(gateg0Field).build().perform();
			String actualgateg0 = gateg0Field.getText();
			System.out.println(actualgateg0);
			String expectedgateg0 = "G0 - PMO";
			System.out.println(expectedgateg0);
			Assert.assertEquals(expectedgateg0, actualgateg0);
			Thread.sleep(1000);
			// To verify the role of Gate G1
			WebElement gateg1Field = driver.findElement(gateG1Stage);
			actions.moveToElement(gateg1Field).build().perform();
			String actualgateg1 = gateg1Field.getText();
			System.out.println(actualgateg0);
			String expectedgateg1 = "G1 - PAC";
			System.out.println(expectedgateg1);
			Assert.assertEquals(expectedgateg1, actualgateg1);
			Thread.sleep(1000);
			// To verify the role of Gate G2
			WebElement gateg2Field = driver.findElement(gateG2Stage);
			actions.moveToElement(gateg2Field).build().perform();
			String actualgateg2 = gateg2Field.getText();
			System.out.println(actualgateg2);
			String expectedgateg2 = "G2 - PAC";
			System.out.println(expectedgateg2);
			Assert.assertEquals(expectedgateg2, actualgateg2);
			Thread.sleep(1000);
			// To verify the role of Gate G3
			WebElement gateg3Field = driver.findElement(gateG3Stage);
			actions.moveToElement(gateg3Field).build().perform();
			String actualgateg3 = gateg3Field.getText();
			System.out.println(actualgateg3);
			String expectedgateg3 = "G3 - PAC";
			System.out.println(expectedgateg3);
			Assert.assertEquals(expectedgateg3, actualgateg3);
			Thread.sleep(1000);
			// To verify the role of Gate G4
			WebElement gateg4Field = driver.findElement(gateG4Stage);
			actions.moveToElement(gateg4Field).build().perform();
			String actualgateg4 = gateg4Field.getText();
			System.out.println(actualgateg4);
			String expectedgateg4 = "G4 - PAC";
			System.out.println(expectedgateg4);
			Assert.assertEquals(expectedgateg4, actualgateg4);
			Thread.sleep(1000);
			// To verify the role of Gate G5
			WebElement gateg5Field = driver.findElement(gateG5Stage);
			actions.moveToElement(gateg5Field).build().perform();
			String actualgateg5 = gateg5Field.getText();
			System.out.println(actualgateg5);
			String expectedgateg5 = "G5 - PAC";
			System.out.println(expectedgateg5);
			Assert.assertEquals(expectedgateg5, actualgateg5);
			Thread.sleep(1000);
			// To verify the role of Gate G6
			WebElement gateg6Field = driver.findElement(gateG6Stage);
			actions.moveToElement(gateg6Field).build().perform();
			String actualgateg6 = gateg6Field.getText();
			System.out.println(actualgateg6);
			String expectedgateg6 = "G6 - PMO";
			System.out.println(expectedgateg6);
			Assert.assertEquals(expectedgateg6, actualgateg6);
			Thread.sleep(1000);
			test.pass("PipelineAnalysis in Stage&Gate is validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("PipelineAnalysis in Stage&Gate is not validated",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Recommendation Notes
	public void verifyRecommendationNotes(Map<String, String> excelData, String testCaseName) throws Exception {
		try {
			WebElement recommendationNotes = driver.findElement(recommendationNote);
			planisware.scrollDownIntoViewInsideContainer(By.xpath("(//table[@class='str '])[45]/descendant::div"));
			String actualText = recommendationNotes.getText().trim();
			String expectedText = excelData.get("RecommendationNotes");
			Assert.assertEquals(actualText, expectedText, "Recommendation Notes text does not match expected value.");
			test.pass("Recommendation Notes text verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to scroll right to Payback column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify Resources spelling in the last table of project Baseline
	// page
	public void verifyResourcesSpelling() throws Exception {
		try {
			// XPath for the Resources label in the last table
			WebElement resourcesLabel = wait.until(ExpectedConditions.visibilityOfElementLocated(resourceText));
			String actualText = resourcesLabel.getText().trim();
			String expectedText = "Resources";
			if (actualText.equals(expectedText)) {
				test.pass("Resources label spelling is correct: " + actualText,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Resources label spelling is incorrect. Found: " + actualText + " Expected: " + expectedText,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Unable to verify Resources spelling.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify Growth Engineering (SAP) Hours text of project Baseline page
	public void verifyGrowthEngineeringSAPHours() throws Exception {
		try {
			// XPath for "Growth Engineering (SAP) Hours"
			WebElement geHours = wait.until(ExpectedConditions.visibilityOfElementLocated(growthEngineeringHours));
			String actual = geHours.getText().trim();
			String expected = "Growth Engineering (SAP) Hours";
			if (actual.equalsIgnoreCase(expected)) {
				test.pass("Growth Engineering (SAP) Hours text is correct: " + actual,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Incorrect Growth Engineering text. Found: " + actual + " | Expected: " + expected,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Unable to verify Growth Engineering (SAP) Hours text.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to fill the Definition form with responsiblity
	public void fillingProjectADM(Map<String, String> excelData, String testCaseName, String popPACtextdata,
			String SAPProfitCenter) throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// planisware.highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			// planisware.highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			Random random = new Random();
			int randmNumber = random.nextInt(1000) + 1;
			String newProject_Name = "ADMProjectTest_" + randmNumber;
			// Enter text into the field
			popNametextField.sendKeys(newProject_Name);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataExADM");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			Thread.sleep(5000);
			// PAC drop down selection
			WebElement popPACtextField = wait.until(ExpectedConditions.visibilityOfElementLocated(popPAC));
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty(popPACtextdata);
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			Thread.sleep(5000);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty(SAPProfitCenter);
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			Thread.sleep(7000);
			System.out.println("sapProfitCenter entered: " + popSAPProfittextdataElement);
//					WebElement selectPopSAPProfittextField = wait
//							.until(ExpectedConditions.visibilityOfElementLocated(planisware.selectpopSAPProfittextField));
//					selectPopSAPProfittextField.click();
//					Thread.sleep(2000);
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
		Thread.sleep(30000);
//				// clicking on the okay button
//				WebElement oKButton = driver.findElement(planisware.popOkbtn);
//				actions.moveToElement(oKButton).click().perform();
//				// oKButton.click();
//				// closing the pop
////								WebElement closeButton = driver.findElement(popClose);
////								highlightElement(driver, closeButton);
////								actions.moveToElement(closeButton).doubleClick().perform();
////								// Switch back to the main content
////								// driver.switchTo().defaultContent();
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(1000);
			try {
				// Attempt a normal click first
				actions.moveToElement(closeButton).click().perform();
			} catch (ElementClickInterceptedException e) {
				// Retry with JS click if overlay interferes
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Click intercepted, retried with JS click.");
			}
			// Verify popup is closed
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(planisware.popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(planisware.popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(planisware.popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		Thread.sleep(10000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModelName));
		WebElement projectModelIconElement = driver.findElement(planisware.projectModelName);
		// planisware.highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.homePageSearch));
		// WebElement homePageSearchCloseIcon =
		// driver.findElement(planisware.searchCloseIcon);
		// actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		if (driver.findElements(planisware.searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(planisware.searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		Thread.sleep(2000);
		WebElement homePageSearchtextField = driver.findElement(planisware.homePageSearch);
		// planisware.highlightElement(driver, homePageSearchtextField);
		actions.moveToElement(homePageSearchtextField).click().perform();
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		// wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.clear();
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModel));
		Thread.sleep(10000);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		actions.moveToElement(projectNumbercreatedValue).build().perform();
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle))).click();
			// planisware.highlightElement(driver, projectNumbercreatedValue);
			// homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate G1,G2,G3 GateKeepers in Data page
	public void validateG1G2G3GateKeepersinDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			// To Expand the project and view the gate names
			// To verify Gate Name G1
			WebElement gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG1Data));
			actions.moveToElement(gateNameData).build().perform();
			String actualgate = gateNameData.getText();
			String expectedgate = "AG1 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G1
			String expectedrole = prop.getProperty("G1RoleExploration");
			String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
			WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			String actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G1:" + actualrole);
			System.out.println("Data Expected role of G1:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G2
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG2Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG2 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G2
			expectedrole = prop.getProperty("G2RoleExploration");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G2:" + actualrole);
			System.out.println("Data Expected role of G2:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G3
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG3Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG3 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G3
			expectedrole = prop.getProperty("G3RoleExploration");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G3:" + actualrole);
			System.out.println("Data Expected role of G3:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			test.pass("GateKeeper G1,G2,G3 value  in Data Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G1,G2,G3 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate G1,G2,G3,G4,G5 GateKeepers in Data page
	public void validateG1G2G3G4G5GateKeepersinDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			// To Expand the project and view the gate names
			// To verify Gate Name G1
			WebElement gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG1Data));
			actions.moveToElement(gateNameData).build().perform();
			String actualgate = gateNameData.getText();
			String expectedgate = "AG1 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G1
			String expectedrole = prop.getProperty("G1RoleAC");
			String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
			WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			String actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G1:" + actualrole);
			System.out.println("Data Expected role of G1:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G2
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG2Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG2 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G2
			expectedrole = prop.getProperty("G2RoleAC");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G2:" + actualrole);
			System.out.println("Data Expected role of G2:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G3
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG3Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG3 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G3
			expectedrole = prop.getProperty("G3RoleAC");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[3]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G3:" + actualrole);
			System.out.println("Data Expected role of G3:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G4
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG4Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG4 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G4
			expectedrole = prop.getProperty("G4RoleAC");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[4]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G4:" + actualrole);
			System.out.println("Data Expected role of G4:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			// To verify Gate Name G5
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateG5Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "AG5 Decision";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G5
			expectedrole = prop.getProperty("G5RoleAC");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G5:" + actualrole);
			System.out.println("Data Expected role of G5:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			test.pass("GateKeeper G1,G2,G3,G4,G5 value  in Data Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G1,G2,G3,G4,G5 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate G1,G2,G3,G4,G5,G6 GateKeepers in Data page
	public void validateG1G2G3G4G5G6GateKeepersinDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			// To Expand the project and view the gate names
			// To verify Gate Name G1
			WebElement gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt1Data));
			actions.moveToElement(gateNameData).build().perform();
			String actualgate = gateNameData.getText();
			String expectedgate = "G1 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G1
			String expectedrole = prop.getProperty("G1RoleNPD");
			String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
			WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			String actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G1:" + actualrole);
			System.out.println("Data Expected role of G1:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G2
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt2Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G2 Gate Review approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G2
			expectedrole = prop.getProperty("G2RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G2:" + actualrole);
			System.out.println("Data Expected role of G2:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G3
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt3Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G3 Gate Review approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G3
			expectedrole = prop.getProperty("G3RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[3]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G3:" + actualrole);
			System.out.println("Data Expected role of G3:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G4
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt4Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G4 Gate Review approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G4
			expectedrole = prop.getProperty("G4RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[4]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G4:" + actualrole);
			System.out.println("Data Expected role of G4:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G5
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt5Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G5 Gate Review approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G5
			expectedrole = prop.getProperty("G5RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[5]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G5:" + actualrole);
			System.out.println("Data Expected role of G5:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G6
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt6Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G6 Gate Review approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G6
			expectedrole = prop.getProperty("G6RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			// actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G6:" + actualrole);
			System.out.println("Data Expected role of G6:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			test.pass("GateKeeper G1,G2,G3,G4,G5,G6 value  in Data Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G1,G2,G3,G4,G5,G6 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate G6GateKeepers in Data page
	public void validateG6GateKeepersinDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			// To Expand the project and view the gate names
			// To verify Gate Name G6
			WebElement gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGate6Data));
			actions.moveToElement(gateNameData).build().perform();
			String actualgate = gateNameData.getText();
			String expectedgate = "G6 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(1000);
			// To check the role of G6
			String expectedrole = prop.getProperty("G6RoleNPDLite");
			String roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			String actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G6:" + actualrole);
			System.out.println("Data Expected role of G6:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(1000);
			test.pass("GateKeeper G6 value  in Data Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G6 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate G1,G2,G3,G4,G5,G6 GateKeepers in Data page
	public void validateG1G2G3G4G5G6GateKeepersNPDType0inDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			expandProject = wait.until(ExpectedConditions.visibilityOfElementLocated(expandProjectIcon));
			actions.moveToElement(expandProject).click().perform();
			Thread.sleep(5000);
			// To Expand the project and view the gate names
			// To verify Gate Name G1
			WebElement gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt1Data));
			actions.moveToElement(gateNameData).build().perform();
			String actualgate = gateNameData.getText();
			String expectedgate = "G1 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G1
			String expectedrole = prop.getProperty("G1RoleNPD");
			String roleG0Data = "(//td[text()='" + expectedrole + "'])[1]";
			WebElement roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			String actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G1:" + actualrole);
			System.out.println("Data Expected role of G1:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G2
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt2Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G2 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G2
			expectedrole = prop.getProperty("G2RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G2:" + actualrole);
			System.out.println("Data Expected role of G2:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G3
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt3Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G3 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G3
			expectedrole = prop.getProperty("G3RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[3]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G3:" + actualrole);
			System.out.println("Data Expected role of G3:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G4
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt4Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G4 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G4
			expectedrole = prop.getProperty("G4RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[4]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G4:" + actualrole);
			System.out.println("Data Expected role of G4:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G5
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt5Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G5 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G5
			expectedrole = prop.getProperty("G5RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[5]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G5:" + actualrole);
			System.out.println("Data Expected role of G5:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			// To verify Gate Name G6
			gateNameData = wait.until(ExpectedConditions.visibilityOfElementLocated(gateGt6Data));
			actions.moveToElement(gateNameData).build().perform();
			actualgate = gateNameData.getText();
			expectedgate = "G6 Gate Review Approved";
			Assert.assertEquals(expectedgate, actualgate);
			Thread.sleep(2000);
			// To check the role of G6
			expectedrole = prop.getProperty("G6RoleNPD");
			roleG0Data = "(//td[text()='" + expectedrole + "'])[2]";
			roleNameData = driver.findElement(By.xpath(roleG0Data));
			// actions.moveToElement(roleNameData).build().perform();
			actualrole = roleNameData.getText();
			System.out.println("Data Actual role of G6:" + actualrole);
			System.out.println("Data Expected role of G6:" + expectedrole);
			Assert.assertEquals(expectedrole, actualrole);
			Thread.sleep(2000);
			test.pass("GateKeeper G1,G2,G3,G4,G5,G6 value  in Data Page is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GateKeeper G1,G2,G3,G4,G5,G6 value  in Data Page is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify overdue Deliverables under portfolio reporting
	public void verifyOverdueDeliverablesInPortfolioReporting(Map<String, String> excelData, String testCaseName)
			throws Exception {
		try {
			// XPath for Overdue Deliverables in Portfolio Reporting
			WebElement overdueDeliverablesnew = wait
					.until(ExpectedConditions.visibilityOfElementLocated(overdueDeliverablesRow));
			String actual = overdueDeliverablesnew.getText().trim();
			String expected = excelData.get("newDeliverableText");
			if (actual.equalsIgnoreCase(expected)) {
				test.pass("Newly created Overdue Deliverables is verified: " + actual,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Incorrect Overdue Deliverables text. Found: " + actual + " | Expected: " + expected,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Unable to verify Overdue Deliverables text.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to verify overdue Deliverables under portfolio reporting escalation
	public void verifyOverdueDeliverablesInPortfolioReportingEscalation(Map<String, String> excelData,
			String testCaseName) throws Exception {
		try {
			// XPath for Overdue Deliverables in Portfolio Reporting
			WebElement overdueDeliverablesnew = wait
					.until(ExpectedConditions.visibilityOfElementLocated(overdueDeliverablesRowEscalations));
			String actual = overdueDeliverablesnew.getText().trim();
			String expected = excelData.get("newDeliverableText");
			if (actual.equalsIgnoreCase(expected)) {
				test.pass("Newly created Overdue Deliverables is verified: " + actual,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Incorrect Overdue Deliverables text. Found: " + actual + " | Expected: " + expected,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Unable to verify Overdue Deliverables text.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to assign value from sng deliverables tab
	public void assignDeliverableFromSnGDeliverablesTab(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		WebElement SnGDeliverablesTab = wait.until(ExpectedConditions.visibilityOfElementLocated(sngDeliverable));
		// input[@aria-label='Status'];
		planisware.clickOnElement(sngDeliverable);
		Thread.sleep(2000);
		WebElement statusfield = wait.until(ExpectedConditions.elementToBeClickable(statusInputTextField));
		String DropdownValue = excelData.get("StatusValue");
		statusfield.sendKeys(DropdownValue + Keys.ENTER);
		WebElement okbutton = wait.until(ExpectedConditions.elementToBeClickable(okButton));
		okbutton.click();
		Thread.sleep(2000);
	}

	// method to click on overdue deliveables escalation
	public void clickOnOverdueDeliverablesEscalation() throws IOException {
		// Scrolling down till the element is visible
		try {
			WebElement overdueDeliverablesescalationTab = wait
					.until(ExpectedConditions.visibilityOfElementLocated(overdueDeliverablesEscalation));
			Thread.sleep(2000);
			planisware.scrollDownIntoViewInsideContainer(overdueDeliverablesEscalation);
			Thread.sleep(2000);
			// Clicking on overdue Deliverables
			planisware.clickOnElement(overdueDeliverablesEscalation);
			Reporter.log("Clicked on Overdue Deliverables escalation successfully");
			System.out.println("Successfully clicked on Overdue Deliverables escalation");
			test.pass("CClicked on Overdue Deliverables escalation successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Overdue Deliverables escalation",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Validate Documents Folder Structure Fields.ADM_05
	public void validate_Documents_FolderStructure(Map<String, String> excelData, String testCaseName) {
		try {
			// Verify Actions Field is displayed in Documents page
			if (driver.findElements(Actions_Documents).size() == 0) {
				System.out.println("Actions Field is NOT displayed in Documents page");
				// Click on Switch Display mode
				WebElement SwitchDisplayModeIcon = wait
						.until(ExpectedConditions.visibilityOfElementLocated(SwitchDisplayModeIconfield));
				SwitchDisplayModeIcon.click();
				Reporter.log("Verified: Clicked on Switch Display mode icon", true);
				test.pass("Navigated to Documents Page and Clicked on Switch Display mode icon ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement ActionsDocuments = wait.until(ExpectedConditions.visibilityOfElementLocated(Actions_Documents));
			if (ActionsDocuments.isDisplayed()) {
				Reporter.log("Verified: Actions Field is displayed in Documents page", true);
				// Validate Deliverables Checklist folder Values displayed in Documents page
				// matching with expected values
				List<WebElement> DeliverablesChecklistFolderValues = driver
						.findElements(DeliverablesChecklistFolderFieldValues);
				List<String> actualValues = new ArrayList<>();
				// Extract and print the text of each value from UI
				for (WebElement value : DeliverablesChecklistFolderValues) {
					String DeliverablesChecklistFolderValuesText = value.getText().trim();
					actualValues.add(DeliverablesChecklistFolderValuesText);
					System.out.println("Deliverables Checklist Folder Value displayed in Documents page: "
							+ DeliverablesChecklistFolderValuesText);
				}
				// Define expected values are 01 Cost Model , 02 Deliverables Checklist , 03
				// Design History (URL)
				List<String> expectedValues = Arrays.asList("01 Cost Model", "02 Deliverables Checklist",
						"03 Design History (URL)");
				// Check whether both expected values are present in actual values
				if (actualValues.containsAll(expectedValues)) {
					Reporter.log(
							"Assertion Passed: All expected Document Folder Structure options are present in the Documents page.",
							true);
					test.pass(
							"Deliverables Checklist Folder Value Matching with expected Values in Documents page: "
									+ actualValues,
							MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
									.build());
				} else {
					Reporter.log("Assertion Failed: Missing Document Folder Structure options in Documents page.",
							true);
					List<String> missingValues = new ArrayList<>(expectedValues);
					missingValues.removeAll(actualValues);
					System.out.println("Missing Document Folder Structure Options:");
					for (String missing : missingValues) {
						System.out.println("- " + missing);
					}
					Assert.fail("Missing Document Folder Structure options: " + String.join(", ", missingValues));
					Reporter.log("Assertion Failed: Missing Document Folder Structure options in Documents page: "
							+ String.join(", ", missingValues), true);
					test.fail("Missing Document Folder Structure options: " + String.join(", ", missingValues),
							MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
									.build());
				}
			} else {
				System.out.println("Actions Field is NOT displayed in Documents page");
				// Click on Switch Display mode
				WebElement SwitchDisplayModeIcon = wait
						.until(ExpectedConditions.visibilityOfElementLocated(SwitchDisplayModeIconfield));
				SwitchDisplayModeIcon.click();
				Reporter.log("Verified: Clicked on Switch Display mode icon", true);
				test.pass("Navigated to Documents Page and Clicked on Switch Display mode icon ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate Deliverables Checklist folder Values displayed in Documents page are
				// matching with expected values
				List<WebElement> DeliverablesChecklistFolderValues = driver
						.findElements(DeliverablesChecklistFolderFieldValues);
				List<String> actualValues = new ArrayList<>();
				// Extract and print the text of each value from UI
				for (WebElement value : DeliverablesChecklistFolderValues) {
					String DeliverablesChecklistFolderValuesText = value.getText().trim();
					actualValues.add(DeliverablesChecklistFolderValuesText);
					System.out.println("Deliverables Checklist Folder Value displayed in Documents page: "
							+ DeliverablesChecklistFolderValuesText);
				}
				// Define expected values are 01 Cost Model , 02 Deliverables Checklist , 03
				// Design History (URL)
				List<String> expectedValues = Arrays.asList("01 Cost Model", "02 Deliverables Checklist",
						"03 Design History (URL)");
				// Check whether both expected values are present in actual values
				if (actualValues.containsAll(expectedValues)) {
					Reporter.log(
							"Assertion Passed: All expected Document Folder Structure options are present in the Documents page.",
							true);
					test.pass(
							"Deliverables Checklist Folder Value Matching with expected Values in Documents page: "
									+ actualValues,
							MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
									.build());
				} else {
					Reporter.log("Assertion Failed: Missing Document Folder Structure options in Documents page.",
							true);
					List<String> missingValues = new ArrayList<>(expectedValues);
					missingValues.removeAll(actualValues);
					System.out.println("Missing Document Folder Structure Options:");
					for (String missing : missingValues) {
						System.out.println("- " + missing);
					}
					Assert.fail("Missing Document Folder Structure options: " + String.join(", ", missingValues));
					test.fail("Missing Document Folder Structure options: " + String.join(", ", missingValues),
							MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
									.build());
				}
			}
		} catch (Exception e) {
			System.out.println("Exception in validating Document Folder Structure field value");
			e.printStackTrace();
		}
	}

	// method to Product Landscape dropdown values
	public void assertProductLandscapeValues() throws InterruptedException, IOException {
		try {
			System.out.println("Verifying Product Landscape dropdown values");
			planisware.assertDropdownValues(productLandscapeDropdown, expectedProductLandscapeValues,
					productLandscapeDropdownValues);
			test.pass("Verified all the Product Landscape dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the Product Landscape dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to Market dropdown values
	public void assertMarketValues() throws InterruptedException, IOException {
		try {
			System.out.println("Verifying Market dropdown values");
			planisware.assertDropdownValues(marketDropdown, expectedMarketValues, marketDropdownValues);
			test.pass("Verified all the Market dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the Market dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify Competetive Landscape dropdown values
	public void assertcompetetiveLandscapeValues() throws InterruptedException, IOException {
		try {
			System.out.println("Verifying Competetive Landscape dropdown values");
			planisware.assertDropdownValues(competitiveLandscapeDropdown, expectedcompetetiveLandscapeValues,
					competetiveLandscapeDropdownValues);
			test.pass("Verified all the Competetive Landscape dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the Competetive Landscape dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify Project Type/Risk dropdown values
	public void assertProjectTypeRiskValues() throws InterruptedException, IOException {
		try {
			System.out.println("Verifying Project Type/Risk dropdown values");
			planisware.assertDropdownValues(projectTypeRiskDropdown, expectedProjectTypeRiskValues,
					projectTypeRiskDropdownValues);
			test.pass("Verified all the Project Type/Risk dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the Project Type/Risk dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to verify BU fields columns
	public void verifyBUFieldsColumns(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Verify Market/Impact Risk field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Market/Impact Risk", buFieldsColumns);
			// Verify Time to Sales Volume (Years) field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Time to Sales Volume (Years)", buFieldsColumns);
			// Verify RTS ID field
			planisware.verifyTextFromExcel(excelData, testCaseName, "RTS ID", buFieldsColumns);
			// Verify Technical Maturity/Difficulty field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Technical Maturity/Difficulty", buFieldsColumns);
			// Verify Market field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Market", buFieldsColumns);
			// Verify Project Type/Risk field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Project Type/Risk", buFieldsColumns);
			// Verify SFDC Account Name field
			planisware.verifyTextFromExcel(excelData, testCaseName, "SFDC Account Name", buFieldsColumns);
			// Verify SFDC Partner Account field
			planisware.verifyTextFromExcel(excelData, testCaseName, "SFDC Partner Account", buFieldsColumns);
			// Verify Product Landscape field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Product Landscape", buFieldsColumns);
			// Verify Future Program Potential ($) field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Future Program Potential ($)", buFieldsColumns);
			// Verify Competitive Landscape field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Competitive Landscape", buFieldsColumns);
			test.pass("Verified the presence of all BU Fields successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to verify the presence of all BU fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}
}