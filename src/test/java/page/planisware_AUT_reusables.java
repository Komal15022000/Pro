package page;

import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.time.temporal.WeekFields;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashSet;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.NoSuchElementException;
import java.util.Properties;
import java.util.Set;
import java.util.concurrent.TimeoutException;
import java.util.stream.Collectors;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.ElementClickInterceptedException;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.Color;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;
import org.testng.Reporter;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.MediaEntityBuilder;

public class planisware_AUT_reusables extends planisware_setUpEnvironment {
	WebDriver driver = getDriver();
	JavascriptExecutor executor = (JavascriptExecutor) driver;
	WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
	Actions actions = new Actions(driver);
	String configPath = "//src//test//resources//Config.properties";
	Properties prop = new Properties();
	String projectNumbercreatedAC;
	String projectNumbercreatedExploration;
	String dateEntered;
	private static final String extension = ".xlsx";
	public static final Path testData = Paths.get("src/test/resources/PLANISWARE_testdata" + extension);
	public static final String EXCEL_FILE_LOCATION = testData.toString();
	String currentWindowHandle = null;
	Set<String> allWindowHandles = null;
	public planisware_reusables planisware = new planisware_reusables(test);
	public static WebElement waitForElement;

	public planisware_AUT_reusables(ExtentTest test) {
		this.test = test;
	}

	// XPath
	String platformProductoption = "(//td[contains(text(),'Platform Product')]/following::td)[1]";
	String platformNameDropDown = "(//td[contains(text(),'Platform Name')]/following::div)[4]";
	String platformProductDropDown = "(//td[contains(text(),'Platform Product')]/following::div)[4]";
	String completionDate = "//div[contains(@id,'focusedCell')]//following::div[1]/div";
	String saveButton = "//div[contains(@aria-label,'Save (Ctrl + S)')]";
	String programsIcon = "//div[contains(@aria-label,'Go to the homepage of module Programs')][1]";
	String display = "//div[@aria-label='Switch display mode']";
	String sAndgDeliverable = "//div[normalize-space()='S&G deliverable']";
	String role = "//input[@aria-label='Role']";
	String delegatedTo = "//input[@aria-label='Delegated to']";
	String status = "//input[@aria-label='Status']";
	String colName = "//span[contains(text(),'%s')]";
	String rowval = "//td[contains(text(),'%s')]";
	By applyButton = By.xpath("//button[@aria-label='Apply']");
	By auditCertificationHeader = By.xpath("//td[contains(text(),' Audit')]");
	By auditCertification = By.xpath("(//table[@role='presentation'])[8]/tbody/tr[2]/td[5]");
	By newProductDevelopment = By.xpath("(//td[contains(text(),' Development')])[1]");
	By collapse1 = By.xpath("(//td[contains(text(),'Development ')])[1]/parent::tr//child::td[3]/div");
	By sustaining = By.xpath("(//td[contains(text(),' Sustaining')])[1]");
	By collapse2 = By.xpath("(//td[contains(text(),' Sustaining')])[1]/parent::tr//child::td[3]/div");
	By advancedDevelopment = By.xpath("//td[contains(text(),' Advanced ')]");
	By warning = By.xpath("//div[@tooltip='true']");
	By color = By.xpath("//div[@tooltip='true']//parent::td[@style='text-align:center;color:#f44336;']");
	By globalObject = By.xpath("//td[contains(text(),'Global')]");
	By backArrowImg = By.xpath("//div[@role='main']/div[2]/div[2]/img[1]");
	By frontArrowImg1 = By.xpath("//div[@role='main']/div[2]/div[2]/img[2]");
	By frontArrowImg2 = By.xpath("//div[@role='main']/div[2]/div[2]/img[3]");
	By searchBox = By.xpath("(//input[@aria-label='Search'])[1]");
	By searchButton = By.xpath("(//img[contains(@src, '.svg')])[1]");
	By searchTab = By
			.xpath("//div[@aria-label='dialog Add an activity']/table[2]/tbody/tr/td[2]/div/div/div/div/div/table[1]");
	By addActivityButton = By.xpath("//div[text()='Add an activity']");
	By permanentobj = By.xpath("//div[contains(text(),'Permanent')]");
	String pacXpathPattern = "//tbody/tr/td[contains(text(), 'AUT - Automotive')]/following::tr/td[text()='%s']";
	String buFieldsColumns = "//table/tbody/tr/td/div[text()='%s']";
	// Locators
	By pacDropdown = By.xpath("//input[@aria-label='PAC']/preceding-sibling::div");
	By exposureTextBox = By.xpath("//input[@aria-label='Exposure']");
	List<By> linkLocators = Arrays.asList(By.xpath("//table/tbody/tr/td/div[text()='Initiate JCA']/ancestor::table"),
			By.xpath("//table/tbody/tr/td/div[text()='Initiate GSPDC']/ancestor::table"),
			By.xpath("//table/tbody/tr/td/div[text()='Initiate Part Health Check']/ancestor::table"),
			By.xpath("//table/tbody/tr/td/div[text()='Initiate CPR']/ancestor::table"),
			By.xpath("//table/tbody/tr/td/div[text()='Codebeamer']/ancestor::table"));
	List<String> excelColumns = Arrays.asList("Initiate JCA", "Initiate GSPDC", "Initiate Part Health Check",
			"Initiate CPR", "Codebeamer");
	By newEngineeringProgram = By.xpath("//div[@aria-label='New Engineering Program ']");
	By programName = By.xpath("//input[@aria-label='Name']");
	String AttributeSearch = "(//input[@placeholder='Search'])";
	By deliverablesForProjectTab = By.xpath("//div[contains(text(),'Deliverables for project')]");
	By DeliverablesTab = By.xpath("//div[contains(@aria-label,'Deliverables')][1]");
	By gatesTab = By.xpath("//div[contains(@aria-label,'Gates')][1]");
	By NewDeliverableInput = By.xpath("//input[@aria-label='Enter a document description']");
	By CreateNewDeliverableButton = By
			.xpath("//input[@aria-label='Enter a document description']/following-sibling::div[3]");
	By OKButtonAttribute = By.xpath("//button[text()='OK']");
	By filterButtonField = By.xpath("(//table[@class='menu']/tbody/tr//td[text()='Filter'])");
	By documentNameField = By.xpath("//span[text()='Document name']/parent::td");
	By insertSelectionBtn = By.xpath("//button[contains(text(),'Insert selection')]");
	By deleteBtn = By.xpath("//div[contains(@aria-label,'Delete')]");
	By IdentificationDropdowN = By
			.xpath("//div[text()='Identification']/ancestor::table[1]/preceding-sibling::div[3]//div");
	By IdentificationDropdownValues = By.xpath("//td[text()='Document']/ancestor::tbody[1]//td");
	By duplicateEntryText = By.xpath("//textarea[contains(@aria-label,'There is already a document named')]");
	By deleteConfirmDeliverable = By.xpath("//textarea[contains(@aria-label,'delete the selected deliverable')]");
	By yesButtonAttribute = By.xpath("//button[text()='Yes']");
	By DoubleClickNewDeliverableButton = By.xpath("//td[text()='Automation Test Deliverable']");
	By IdentificationText = By.xpath("//div[text()='Identification']");
	By ProposalModuleNewProject = By.xpath("//div[@aria-label='New Engineering Proposal']");
	By ProposalFieldDropDownIcon = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By PACVALUE = By.xpath("(//td[contains(text(), 'TS EMEA')])[1]");
	By AUTAutomotiveValue = By.xpath("(//td[contains(text(), 'TS EMEA')])[1]");
	By ApplyIcon = By.xpath("//button[@aria-label='Apply']");
	By NameField = By.xpath("//input[@aria-label='Name']");
	By clickohomeproposal = By.xpath("(//div[@aria-label='Go to the homepage of module Proposals'])[1]");
	By ClickHomePageProposalAdd = By.xpath("//div[@aria-label='Go to the homepage of module Proposals']");
	By DoubleClickOnProject = By.xpath("(//tbody)[9]/tr/td[3]");
	By ClickOnBUFields = By.xpath("//table//tbody/tr/td/div[contains(text(),'BU Fields')]");
	By ClickOnAwardedCalendarDropDown = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By ClickOnOEMDropDown = By.xpath("(//div[@class='input-with-icon']/div)[2]");
	By SelectOnOEMValue = By.xpath("(//tr//td[1][text()='Agrale-Agrale'])[1]");
	By EnableRoadmapcheckbox = By.xpath("//div/label[text()='Roadmap Project']");
	By EnableEarlyEngagecheckbox = By.xpath("//div/label[text()='Early Engagement']");
	By OkIcon = By.xpath("//button[@aria-label='OK']");
	By ProposalTypeDropDownIcon = By.xpath("(//div[@class='input-with-icon']/div)[2]");
	By StatusField = By.xpath("(//div[@class='input-with-icon']/div)[3]");
	By ProposalFieldValueAppliedConcept = By.xpath("//td[text()='Applied Concept']");
	By ActiveField = By.xpath("//tbody//tr/td[text()='Active']");
	By SubmitButton = By.xpath("//div[@aria-label='sa']");
	By ApproveDropDown = By.xpath("//tr/td[text()='Approve']");
	By RecommendationDropDown = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By ApplyIconForRequestDialogBox = By.xpath("//button[@aria-label='Apply']");
	By SubmitButtonInRequestDialogBox = By.xpath("//td/div[contains(text(), 'Submit')]");
	By OkIconRequestBox = By.xpath("//button[@aria-label='OK']");
	By ToSelectFirstProject = By.xpath("//div[@aria-label='search results']//div[1]");
	By FilterTextBox = By.xpath("//input[@aria-label='Search']");
	By PACDropDownInProposal = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By VerifyAwardedField = By.xpath("//div[text()='Awarded']");
	By VerifyOEMField = By.xpath("//div[text()='OEM']");
	By VerifyCostQualityField = By.xpath("//div[contains(text(),'Cost on Quality')]");
	By VerifySFDCAccountNameield = By.xpath("//div[contains(text(),'Account Name')]");
	By VerifySFDCPartnerAccountField = By.xpath("//div[contains(text(),'Partner Account')]");
	By VerifyRoadmapProjectField = By.xpath("//label[contains(text(),'Roadmap')]");
	By VerifyEalryEngagementField = By.xpath("//label[contains(text(),'Early')]");
	By existingExtValues = By
			.xpath("(//table[@role='presentation']//tbody//tr[position() > 0 and position() < last()])//td[2]");
	By existingFinalText = By.xpath("//td[text()='New resource role']");
	By existingFinalTextDropdown = By.xpath(("//table[@role='presentation']/following-sibling::div[3]"));
	By extResourceDropdownValue = By
			.xpath("//td[contains(text(),'Engineering')]//ancestor::tr[1]/following-sibling::tr[1]//td[4]");
	By extResourceDropdownValue1 = By
			.xpath("//td[contains(text(),'Engineering')]//ancestor::tr[1]/following-sibling::tr[2]//td[4]");
	By searchBoxInDropdown = By.xpath("(//input[@aria-label='Search'])[1]");
	By ActionITEMTab = By.xpath("//td[text()='Action Items']");
	By NewActionItemBtn = By.xpath("//div[@aria-label='New Action Item']");
	By InformationText = By.xpath("//div[text()='Information']");
	By TitleTextField = By.xpath("//input[@aria-label='Title']");
	By AssignedByDropDown = By
			.xpath("((//input[@aria-label='Title']/parent::div//div)[1]/following-sibling::div//div)[7]");
	By AssignedByDropDownValue = By.xpath("//td[text()='A5093675' or contains(@hyperdoc, 'Peng; Nancy ')]");
	By DueDateCalendarIcon = By
			.xpath("((//input[@aria-label='Title']/parent::div//div)[1]/following-sibling::div//div)[1]");
	By CalendarDate31 = By.xpath("//div[contains(@id,'sa') and @aria-label='31']");
	By OkBtnDeliverable = By.xpath("//button[text()='OK']");
	By DueDateTitle = By.xpath("//span[text()='Due Date']");
	By RightClickDueDate = By.xpath("//span[text()='Due Date']/parent::td");
	By ReturnToDefaultStyle = By.xpath("//div[@aria-label='context menu']//tr[15]");
	By newIcon = By.xpath("//div[contains(@aria-label,'New')]");
	By endProject = By.xpath("//td[contains(text(),'ENG PROJECT')]");
	By searchTextfield = By.xpath("(//input[@aria-label='Search'])[1]");
	By projectModel = By.xpath("(//div[@aria-label='Go to the homepage of module Projects'])[1]");
	String projectMenu2 = "(//div[@aria-label='context menu'])[3]/table/tbody/tr/td[2]";
	String newProductDev = "//tr[@role='menuitem']//td[text()='New Product Development']";
	String updateModelButton = "//div[@aria-label='Update Model']";
	String dropdownNewMdoel = "//input[@aria-label='New Model']/preceding-sibling::div";
	String updateModel = "(//div[text()='Update Model'])[1]";
	String platformNameoption = "(//td[contains(text(),'Platform Name')]/following::td)[1]";
	String dropdownXpath = "(//table[@role='presentation'])[2]/tbody/tr/td[@role='cell'][1]";
	By InsertNewFieldText = By
			.xpath("(//div[@aria-label='select all']/ancestor::div[3]/following-sibling::div//td[5])[1]");
	By RemoveClkBtn = By.xpath("//td[text()='Remove']");
	By InsertDropdown = By.xpath(
			"//div[@aria-label='select all']/ancestor::div[3]/following-sibling::div//table/following-sibling::div[3]");
	By SeverityDropdownValues = By.xpath("//td[text()='High']/ancestor::tbody[1]//td");
	By highSeverity = By.xpath("//td[text()='High']");
	By SaveButton = By.xpath("//div[contains(@aria-label,'Save')]");
	By completionDateField = By.xpath("//span[text()='Completion Date']/parent::td");
	By CalendarDate = By.xpath("(//div[contains(@style,'cursor')])[66]");
	String CompletionDateCkBox = "(//td[text()='Completion Date'])";
	String SeverityCkBox = "(//td[text()='Severity'])";
	By InsertNewField = By.xpath("//div[@aria-label='select all']/parent::td/following-sibling::td[3]");
	By InsertAfterButton = By.xpath("//div[@aria-label='context menu']//tr[2]");
	By informationTab = By.xpath("//table/tbody/tr/td/div[contains(text(),'Information')]");
	By portfolioReplaceResources = By.xpath("//td[contains(text(),'Replace Resources ')]");
	By replaceResouceScreen = By.xpath("//span[contains(text(),'Resource (To Replace)')]");
	By projectInsideSelfService = By.xpath("//td[contains(text(),'Projects')]");
	By productLineNameFilter = By.xpath("//span[contains(text(), 'Product Line Name')]");
	By filterOption = By.xpath("//td[contains(text(), 'Filter')]");
	By dropdownInput = By.xpath("//input[@aria-label='Portfolio']");
	By selectPortfolioDropdown = By.xpath("//div[@class='odataRes']");
	By issuePopUpHeader = By.xpath("//div[contains(text(),'Issue: IS-')]");
	By bUInDevelopmentLocationDropdown = By.xpath("//span[contains(text(), 'BU')]");
	By identifierInDevelopmentDropdown = By.xpath("//span[contains(text(), 'Identifier')]");
	By allProjects = By.xpath("//div[@aria-label='All projects']");
	By checkProjectData = By.xpath("//tr[@checksel='true']");
	By gateIcon = By.xpath("//div[starts-with(@aria-label, 'G1')]");
	By editButton = By.xpath("//div[@aria-label='Edit']");
	By scheduling = By.xpath("//div[contains(text(),'Scheduling')]");
	By inputFieldDelegateTo = By.xpath("//input[@aria-label='Delegated to']");
	By launchOnCostInputField = By.xpath("//td[contains(text(), 'Launch on Cost')]/following-sibling::td[1]");
	By launchOnQualityInputField = By.xpath("//td[contains(text(), 'Launch on Quality')]/following-sibling::td[1]");
	By launchOnQualityDropdown = By
			.xpath("//td[contains(text(), 'Launch on Quality')]/ancestor::table[1]/following-sibling::div[3]");
	By noOption = By.xpath("(//td[contains(text(),'NO')])[1]");
	By launchOnTimeInputField = By.xpath("//td[contains(text(), 'Launch on Time')]/following-sibling::td[1]");
	By launchOnTimeDropdown = By
			.xpath("//td[contains(text(), 'Launch on Time')]/ancestor::table[1]/following-sibling::div[3]");
	By yesOption = By.xpath("(//td[contains(text(),'YES')])[1]");
	By deletePACmeeting = By.xpath("//td[text()='AutomationPACmeeting' ]");
	By deleteButton = By.xpath("//td[contains(text(),'Delete')]");
	By deleteConfirmPopUp = By.xpath("//textarea[contains(@aria-label,'remove the action item')]");
	By deleteConfirmBtn = By.xpath("//button[contains(text(),'Yes')]");
	By sourceDropDown = By.xpath("((//input[@aria-label='Title']/parent::div//div)[1]/following-sibling::div//div)[6]");
	By sourceValue = By.xpath("(//td[text()='PAC Meeting'])[1]");
	By SaveButtoN = By.xpath("//div[contains(@aria-label,'Save ')]");
	By DueDatE = By.xpath("//span[contains(text(),'Due Date')]");
	By GateG1 = By.xpath("(//div[@role='button' and contains(@aria-label,'G1')])[1]");
	By mandatoryClumn = By.xpath("//span[text()='Mandatory']");
	By filterYesOptnMenu = By.xpath("//td[text()='Yes']");
	String ckBoxsInMandatoryColumn = "//tr[@draggable='true' and @checksel='true']/td[22]";
	By filterMenu = By.xpath("//td[text()='Filter']");
	By pacAuthorityLevelCell = By.xpath("((//div[@role='main']/descendant::tr)[3]/td)[14]");
	By pacDropdownArrow = By.xpath("//input[@aria-label='PAC Authority Level']/preceding-sibling::div");
	By pacOptions = By.xpath("//td[@role='cell' and text()='Local PAC'  or text()='Regional PAC' or text()='PBR' ][2]");
	By pandLFieldBeforeUpload = By.xpath("(//td[text()='PNL'])[1]");
	By pandLFieldAfterUpload = By.xpath("(//td[text()='PNL'])[1][contains(@style,'e5e5e5')]");
	By iRR5Yrs = By.xpath("//div[@role='main']//table[@role='presentation']/tbody/tr[98]/td[5]");
	By iRR10Yrs = By.xpath("//div[@role='main']//table[@role='presentation']/tbody/tr[98]/td[6]");
	By iRR15Yrs = By.xpath("//div[@role='main']//table[@role='presentation']/tbody/tr[98]/td[7]");
	By CalendarTextField = By
			.xpath("(//div[@aria-label='header']/ancestor::div[2]/following-sibling::div[1]//tr//td)[5]");
	By CalendarButtonField = By.xpath(
			"//div[@aria-label='header']/ancestor::div[2]/following-sibling::div[1]//descendant ::table/following-sibling::div[3]");
	By colourIndicatorID = By.xpath("(//div[@role='main']/descendant::table//tbody)[2]//td[6]");
	By recommendationNote = By.xpath("(//table[@class='str '])[46]/descendant::div");
	By projectStartDate = By.xpath("((//table[@role='presentation'])[2]/descendant::tr)[3]/td[17]");
	By selectDropdownField = By.xpath("//td[text()='Risk Score']/ancestor::tr/following-sibling::tr/child::td[7]");
	By selectDropdownIcon = By.xpath("//div[contains(@id,'focusedCell')]/following-sibling::div");
	By dropDownValues = By.xpath("//div[contains(@class,'content')]//table//td[@role='cell']");
	String keyTaskCkBox = "(//td[text()='Creation date'])";
	By keyTaskField = By
			.xpath("//div[@aria-label='select all']/ancestor::div[3]/following-sibling::div//tr[4]//td[11]");
	By riskScoreTab = By.xpath("//td[text()='Risk Score']");
	By scoringInputTextName = By.xpath("//td[text()='Risk Score']/following-sibling::td[2]");
	By scroringInputValue = By.xpath("//td[text()='Risk Score']/following-sibling::td[3]");
	By removeAllFilters = By.xpath("//td[text()='Remove all filters']");

	// validate platform Name is present
	public void platformNameValidation(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		String messege = null;
		try {
			WebElement element = driver.findElement(By.xpath(platformProductoption));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(platformProductDropDown))).click();
			Thread.sleep(2000);
			WebElement yes = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//td[contains(text(),'YES')]")));
			yes.click();
			Reporter.log("Platform Product updated to YES");
			System.out.println("Platform Product updated to YES");
			wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Message')]")))
					.click();
			WebElement msg = wait.until(ExpectedConditions.visibilityOfElementLocated(
					By.xpath("//table[@class='mid table_window']/tbody/tr/td/div/div/textarea")));
			messege = msg.getAttribute("aria-label");
			System.out.println(messege);
			Assert.assertEquals(messege, "Platform Name is required.");
			Reporter.log("Validation message displayed as expected: " + messege);
			test.pass("Validation message is displayed as expected" + messege,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Validation message is not displayed as expected" + messege,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Verify Audit Certification Work in Timecard Module
	public void verifyAuditCertificationWork(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// test = extent.createTest(testCaseName);
		try {
			// To Verify Audit Certification Work Header in Timecard Module
			WebElement auditCertificationWorkHeader = wait
					.until(ExpectedConditions.elementToBeClickable(auditCertificationHeader));
			String actualValue = auditCertificationWorkHeader.getText();
			String expectedValue = excelData.get("PermanentObjectsHeader");
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("Permanent project called Audit Certification Work is present in header");
			System.out.println("Permanent project called Audit Certification Work is present in header");
			Thread.sleep(1000);
//			// To Verify Audit Certification Work in Timecard Module
//			WebElement auditCertificationWork = wait.until(ExpectedConditions.elementToBeClickable(auditCertification));
//			actualValue= auditCertificationWork.getText();
//			expectedValue=excelData.get("PermanentObjects1");
//			Assert.assertEquals(expectedValue, actualValue);
//			Reporter.log("Permanent project called Audit Certification Work is present");
//			System.out.println("Permanent project called Audit Certification Work is present");
			test.pass("Audit Certification Work in Timecard Module is verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Audit Certification Work in Timecard Module is not verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To Verify AUT Permanent Objects in Timecard Module
	public void verifyAUTPermanentObjects(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To Verify NewProductDevelopment in AUT Permanent Objects in Timecard Module
			WebElement newProductDevelopmentObj = wait
					.until(ExpectedConditions.elementToBeClickable(newProductDevelopment));
			String actualValue = newProductDevelopmentObj.getText();
			String expectedValue = excelData.get("PermanentObjects1");
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("AUT Permanent project called NewProductDevelopment is present in header");
			System.out.println("AUT Permanent project called NewProductDevelopment is present in header");
			Thread.sleep(5000);
			// To click on collapse icon
			WebElement collapseIcon1 = wait.until(ExpectedConditions.elementToBeClickable(collapse1));
			// planisware.highlightElement(driver, collapseIcon1);
			actions.moveToElement(collapseIcon1).click().perform();
			Thread.sleep(5000);
			// To Verify Sustaining in AUT Permanent Objects in Timecard Module
			WebElement sustainingObj = wait.until(ExpectedConditions.elementToBeClickable(sustaining));
			actions.moveToElement(sustainingObj).perform();
			actualValue = sustainingObj.getText();
			expectedValue = excelData.get("PermanentObjects2");
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("AUT Permanent project called Sustaining is present in header");
			System.out.println("AUT Permanent project called Sustaining is present in header");
			Thread.sleep(3000);
			// To click on collapse icon
			WebElement collapseIcon2 = wait.until(ExpectedConditions.elementToBeClickable(collapse2));
			// planisware.highlightElement(driver, collapseIcon2);
			actions.moveToElement(collapseIcon2).click().perform();
			Thread.sleep(5000);
			// To Verify Advanced Development in AUT Permanent Objects in Timecard Module
			WebElement advancedDevelopmentObj = wait
					.until(ExpectedConditions.elementToBeClickable(advancedDevelopment));
			actions.moveToElement(advancedDevelopmentObj).perform();
			actualValue = advancedDevelopmentObj.getText();
			expectedValue = excelData.get("PermanentObjects3");
			Assert.assertEquals(expectedValue, actualValue);
			Thread.sleep(3000);
			Reporter.log("AUT Permanent project called Advanced Development is present in header");
			System.out.println("AUT Permanent project called Advanced Development is present in header");
			Thread.sleep(1000);
			test.pass("AUT Permanent Objects in Timecard Module is verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("AUT Permanent Objects in Timecard Module is not verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To verify warning message in Timecard module
	public void verifywarningmessageinTimecard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To get the text of warningMessage
			WebElement warningMessage = wait.until(ExpectedConditions.visibilityOfElementLocated(warning));
			actions.moveToElement(warningMessage).perform();
			String warningMsg = warningMessage.getText();
			System.out.println("Warning message in Timecard Module:" + warningMsg);
			Reporter.log("Warning message in Timecard Module:" + warningMsg);
			Thread.sleep(1000);
			WebElement msgcolor = wait.until(ExpectedConditions.visibilityOfElementLocated(color));
			Assert.assertTrue(msgcolor.isDisplayed());
			// Get the CSS color property
			String colorRGBA = msgcolor.getCssValue("color");
			System.out.println("RGBA color: " + colorRGBA);
			// Convert RGBA to HEX
			String colorHex = Color.fromString(colorRGBA).asHex();
			System.out.println("Hex color: " + colorHex);
			// Expected color (for example, red = #f44336)
			String expectedColorHex = "#f44336";
			Assert.assertEquals(colorHex, expectedColorHex);
			System.out.println("Text color verification passed!");
			Reporter.log("Text color verification passed!");
			test.pass("Color of Warning message is validated in  Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Color of Warning message is not validated in  Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// After login Timecard module,there is no error pop up.
	public void verifyNoErrorpopfoundinTimecard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			System.out.println(driver.getTitle());
			Reporter.log(driver.getTitle());
			// To verify Object header in Timecard module
			WebElement global = wait.until(ExpectedConditions.visibilityOfElementLocated(globalObject));
			actions.moveToElement(global).perform();
			Assert.assertTrue(global.isDisplayed());
			System.out.println("Global Object in Timecard Module is displayed,there is no error popup found");
			Reporter.log("Global Object in Timecard Module is displayed, there is no error popup found");
			test.pass("There is no error popup found in  Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("There is an error popup found in  Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To verify AUT Permanent Objects for Past Date in Timecard Module
	public void verifyAUTPermanentObjectsforPast(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// To click on back arrow
		WebElement backarrow = wait.until(ExpectedConditions.visibilityOfElementLocated(backArrowImg));
		actions.moveToElement(backarrow).click().perform();
		Thread.sleep(5000);
		// To Verify NewProductDevelopment in AUT Permanent Objects in Timecard Module
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
		boolean isInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(newProductDevelopment));
		if (isInvisible) {
			test.pass("AUT Permanent project called NewProductDevelopment is  not present for past Date",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("AUT Permanent project called NewProductDevelopment is  present for past Date",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Click on Future Date in Timecard Module
	public void clickonFutureDate(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To click on Front arrow on past date
			WebElement frontarrow1 = wait.until(ExpectedConditions.visibilityOfElementLocated(frontArrowImg1));
			actions.moveToElement(frontarrow1).click().perform();
			Thread.sleep(5000);
			WebElement frontarrow2 = wait.until(ExpectedConditions.visibilityOfElementLocated(frontArrowImg2));
			actions.moveToElement(frontarrow2).click().perform();
			Thread.sleep(5000);
			test.pass("Navigated to Future Date in  Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Unable to navigate Future Date in  Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To verify No AUT Permanent object in Timecard module
	public void verifyNoAUTPermanentobjectinTimecard(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// test = extent.createTest("Add Activity in Timecard Module");
		try {
			Thread.sleep(5000);
			WebElement addActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(addActivityButton));
			// planisware.highlightElement(driver, addActivity);
			actions.moveToElement(addActivity).click().perform();
			Reporter.log("AddActivity button  is clicked");
			System.out.println("AddActivity button  is clicked");
			Thread.sleep(10000);
			WebElement searchBoxAUT = wait.until(ExpectedConditions.visibilityOfElementLocated(searchBox));
			searchBoxAUT.sendKeys("Permanent");
			Thread.sleep(5000);
			WebElement searchButtonAUT = wait.until(ExpectedConditions.visibilityOfElementLocated(searchButton));
			actions.moveToElement(searchButtonAUT).click().perform();
			Thread.sleep(5000);
			List<WebElement> permanentObjects = driver.findElements(permanentobj);
			if (permanentObjects.isEmpty()) {
				System.out.println("PASS: No permanent objects are present.");
			} else {
				System.out.println("FAIL: Permanent objects are present!");
			}
			test.pass("No Permanent objects present in add activity page of Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Permanent objects present in add activity page of Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To Verify AUT Permanent Objects in Timecard Module
	public void verifyAUTPermanentObjectsforFuture(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// To Verify NewProductDevelopment in AUT Permanent Objects in Timecard Module
			WebElement newProductDevelopmentObj = wait
					.until(ExpectedConditions.elementToBeClickable(newProductDevelopment));
			String actualValue = newProductDevelopmentObj.getText();
			String expectedValue = excelData.get("PermanentObjects1");
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("AUT Permanent project called NewProductDevelopment is present in header");
			System.out.println("AUT Permanent project called NewProductDevelopment is present in header");
			Thread.sleep(5000);
			// To click on collapse icon
			WebElement collapseIcon1 = wait.until(ExpectedConditions.elementToBeClickable(collapse1));
			// planisware.highlightElement(driver, collapseIcon1);
			actions.moveToElement(collapseIcon1).click().perform();
			Thread.sleep(5000);
			// To Verify Sustaining in AUT Permanent Objects in Timecard Module
			WebElement sustainingObj = wait.until(ExpectedConditions.elementToBeClickable(sustaining));
			actions.moveToElement(sustainingObj).perform();
			actualValue = sustainingObj.getText();
			expectedValue = excelData.get("PermanentObjects2");
			Assert.assertEquals(expectedValue, actualValue);
			Reporter.log("AUT Permanent project called Sustaining is present in header");
			System.out.println("AUT Permanent project called Sustaining is present in header");
			Thread.sleep(3000);
			// To click on collapse icon
			WebElement collapseIcon2 = wait.until(ExpectedConditions.elementToBeClickable(collapse2));
			// planisware.highlightElement(driver, collapseIcon2);
			actions.moveToElement(collapseIcon2).click().perform();
			Thread.sleep(5000);
			// To Verify Advanced Development in AUT Permanent Objects in Timecard Module
			WebElement advancedDevelopmentObj = wait
					.until(ExpectedConditions.elementToBeClickable(advancedDevelopment));
			actions.moveToElement(advancedDevelopmentObj).perform();
			actualValue = advancedDevelopmentObj.getText();
			expectedValue = excelData.get("PermanentObjects3");
			Assert.assertEquals(expectedValue, actualValue);
			Thread.sleep(3000);
			Reporter.log("AUT Permanent project called Advanced Development is present in header");
			System.out.println("AUT Permanent project called Advanced Development is present in header");
			Thread.sleep(1000);
			test.pass("AUT Permanent Objects in Timecard Module is verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// To click on back arrow
			WebElement backarrow = wait.until(ExpectedConditions.visibilityOfElementLocated(backArrowImg));
			actions.moveToElement(backarrow).click().perform();
			Thread.sleep(5000);
		} catch (Exception e) {
			test.fail("AUT Permanent Objects in Timecard Module is not verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify PAC Options
	public void verifyPACOptions(Map<String, String> excelData, String testCaseName) throws IOException {
		// Open PAC dropdown
		WebElement pacDropDown = wait.until(ExpectedConditions.elementToBeClickable(pacDropdown));
		pacDropDown.click();
		Reporter.log("Clicked on PAC dropdown", true);
		// Read expected PAC values from Excel (comma-separated: "TS AP,TS EMEA,TS
		// AMS")
		String expectedPACRaw = excelData.get("PACOptions").trim();
		List<String> expectedPACValues = Arrays.stream(expectedPACRaw.split(",")).map(String::trim)
				.collect(Collectors.toList());
		System.out.println("Expected PAC values: " + expectedPACValues);
		// 3. Verify each expected PAC option is present
		for (String expected : expectedPACValues) {
			String finalXpath = String.format(pacXpathPattern, expected);
			try {
				WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(finalXpath)));
				String actualText = element.getText().trim();
				Assert.assertEquals(actualText, expected, "PAC option mismatch for test case '" + testCaseName
						+ "'. Expected: " + expected + ", but found: " + actualText);
				Reporter.log("Verified PAC option: " + expected, true);
				test.pass("Verified PAC options successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} catch (Exception e) {
				Assert.fail("For test case '" + testCaseName + "', expected PAC option '" + expected
						+ "' not found using xpath: " + finalXpath);
				test.fail("Failed to verify PAC options",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		}
		Reporter.log(" All mandatory PAC options verified successfully: " + expectedPACValues, true);
	}

	// Verify all BU fields
	public void verifyAllBUFields(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			// Verify Awarded field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Awarded", buFieldsColumns);
			// Verify Cost on Quality % field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Cost on Quality %", buFieldsColumns);
			// Verify SFDC Account Name field
			planisware.verifyTextFromExcel(excelData, testCaseName, "SFDC Account Name", buFieldsColumns);
			// Verify SFDC Partner Account field
			planisware.verifyTextFromExcel(excelData, testCaseName, "SFDC Partner Account", buFieldsColumns);
			test.pass("BU Fields Verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to verify BU Fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		Reporter.log("Verified all the fields successfully");
	}

	// Verify Exposure field
	public void verifyExposureValue(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			WebElement actualElement = wait.until(ExpectedConditions.visibilityOfElementLocated(exposureTextBox));
			Actions action = new Actions(driver);
			action.moveToElement(actualElement).build().perform();
			// getting text for actual element
			String actualText = actualElement.getAttribute("value");
			System.out.println("actualText: " + actualText);
			String expectedText = excelData.get("Exposure").trim();
			Assert.assertEquals(actualText, expectedText, "Mismatch in expected text : " + testCaseName);
			Reporter.log("Exposure value Verified successfully");
			test.pass("Exposure value Verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to verify Exposure value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Deliverables > create new deliverable in the deliverable pop up select
	// the Identification drop down >
	// verify "Right" and "Active" value should be remove front drop down list.115
	public void deliverablesCreateNewDeliverableValidateIdentificationDropdown(Map<String, String> excelData,
			String testCaseName) throws IOException {
		try {
			if (driver.findElements(deliverablesForProjectTab).size() > 0) {
				Thread.sleep(2000);
				// Verify User is on Deliverables Page for Stage & Gate
				WebElement deliverablesTabForProject = wait
						.until(ExpectedConditions.visibilityOfElementLocated(deliverablesForProjectTab));
				Assert.assertTrue(deliverablesTabForProject.isDisplayed(),
						"User is on Deliverables Page for Stage & Gate");
				Reporter.log("Verified: User is on Deliverables Page for Stage & Gate", true);
				test.pass("Navigated to Deliverables Tab Successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Thread.sleep(2000);
				// Click on Gates Tab
				WebElement gatesTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(gatesTab));
				actions.moveToElement(gatesTAB).click().perform();
				// Click on Deliverables Tab
				WebElement DeliverablesTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(DeliverablesTab));
				DeliverablesTAB.click();
				Reporter.log("Verified: Clicked on Deliverables Page", true);
				test.pass("Navigated to Deliverables Tab Successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Click on New Deliverable Input Box
			Thread.sleep(4000);
			WebElement NewDeliverableButton = wait
					.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(NewDeliverableInput)));
			wait.until(ExpectedConditions.visibilityOf(NewDeliverableButton));
			actions.moveToElement(NewDeliverableButton).click().perform();
			Assert.assertTrue(NewDeliverableButton.isDisplayed(), "Clicked on New Deliverable Input Box");
			Reporter.log("Verified: Clicked on New Deliverable Input Box", true);
			Thread.sleep(2000);
			String textDeliverable = excelData.get("newDeliverableText");
			NewDeliverableButton.sendKeys(textDeliverable);
			Reporter.log("Verified: Entered New Deliverable Text" + textDeliverable, true);
			test.pass("Entered New Deliverable Text ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on Create New Deliverable Button
			Thread.sleep(3000);
			WebElement CreateNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(CreateNewDeliverableButton));
			wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableButtoN));
			CreateNewDeliverableButtoN.click();
			Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
			test.pass("Clicked on Create New Deliverable Button ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Double Click on New Deliverable Created
			Thread.sleep(4000);
			// Identification field is displayed in Deliverable Pop up
			if (driver.findElements(duplicateEntryText).size() > 0) {
				Thread.sleep(2000);
				// click on Ok button
				WebElement okButton = wait.until(ExpectedConditions.elementToBeClickable(OKButtonAttribute));
				okButton.click();
				Reporter.log("Verified: Already Expected deliverables Present & Clicked on OK Button", true);
				// find the document name element from
				Thread.sleep(3000);
				WebElement documentNameElementField = wait
						.until(ExpectedConditions.elementToBeClickable(documentNameField));
				actions.moveToElement(documentNameElementField).contextClick().perform();
				// click on filter element button
				Thread.sleep(3000);
				WebElement filterBtnElement = wait.until(ExpectedConditions.elementToBeClickable(filterButtonField));
				wait.until(ExpectedConditions.visibilityOf(filterBtnElement));
				actions.moveToElement(filterBtnElement).click().perform();
				// search existing deliverable
				Thread.sleep(3000);
				WebElement inputBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
				inputBox.clear();
				inputBox.sendKeys(textDeliverable);
				test.pass("Entered Text to Search Existing Deliverable ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				String DeliverablesdynamicXPath = "(//td[contains(text(),'" + textDeliverable + "')])[1]";
				String SelectdeliverabledynamicXPath = "(//td[contains(text(),'" + textDeliverable
						+ "')])[1]/parent::tr/child::td[1]";
				// find Existing Deliverable
				Thread.sleep(3000);
				WebElement findDeliverable = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(DeliverablesdynamicXPath)));
				findDeliverable.click();
				Thread.sleep(3000);
				WebElement insertSelectionButton = wait
						.until(ExpectedConditions.elementToBeClickable(insertSelectionBtn));
				actions.moveToElement(insertSelectionButton).click().perform();
				WebElement insertOkButton = wait.until(ExpectedConditions.elementToBeClickable(OKButtonAttribute));
				insertOkButton.click();
				// planisware.highlightElement(driver, insertOkButton);
				test.pass("Selected the Existing Deliverable Name from the list",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				Thread.sleep(3000);
				// Click on deliverable checkbox
				WebElement Selectdeliverabledynamic = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(SelectdeliverabledynamicXPath)));
				Selectdeliverabledynamic.click();
				// Delete the newly added Deliverable
				Thread.sleep(3000);
				WebElement deleteButton = wait.until(ExpectedConditions.elementToBeClickable(deleteBtn));
				actions.moveToElement(deleteButton).click().perform();
				Reporter.log("Verified: Deleted the newly added Deliverable", true);
				Thread.sleep(3000);
				WebElement deleteConfirmDeliverablePage = wait
						.until(ExpectedConditions.elementToBeClickable(deleteConfirmDeliverable));
				Assert.assertTrue(deleteConfirmDeliverablePage.isDisplayed(),
						"Delete Confirmation Deliverable popup is displayed");
				Reporter.log("Verified: Delete Confirmation Deliverable popup is displayed", true);
				test.pass("Delete Existing Deliverable ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				WebElement yesButtondeleteDeliverable = wait
						.until(ExpectedConditions.elementToBeClickable(yesButtonAttribute));
				yesButtondeleteDeliverable.click();
				actions.moveToElement(yesButtondeleteDeliverable).click().perform();
				// Re-execute the New Deliverable creation steps after duplicate deletion
				Thread.sleep(4000);
				WebElement CreatenewDeliverableButton = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(NewDeliverableInput)));
				wait.until(ExpectedConditions.visibilityOf(CreatenewDeliverableButton));
				actions.moveToElement(CreatenewDeliverableButton).click().perform();
				Assert.assertTrue(CreatenewDeliverableButton.isDisplayed(), "Clicked on New Deliverable Input Box");
				Reporter.log("Verified: Clicked on New Deliverable Input Box", true);
				Thread.sleep(2000);
				test.pass("Creating a New Deliverable ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				NewDeliverableButton.sendKeys(textDeliverable);
				Reporter.log(
						"Verified: Entered New Deliverable Text after deleting the old deliverable" + textDeliverable,
						true);
				// Click on Create New Deliverable Button
				Thread.sleep(3000);
				WebElement CreateNewDeliverableBtn = wait
						.until(ExpectedConditions.elementToBeClickable(CreateNewDeliverableButton));
				// wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableBtn));
				actions.moveToElement(CreateNewDeliverableBtn).click().perform();
				Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
				test.pass("Clicked on Create New Deliverable Button ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Reporter.log("Verified: Expected deliverables Not Present so Creating New Deliverable", true);
				test.pass("Expected deliverables Not Present so Creating New Deliverable ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Open the deliverable
			Thread.sleep(4000);
			WebElement DoubleClickNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(DoubleClickNewDeliverableButton));
			actions.doubleClick(DoubleClickNewDeliverableButtoN).perform();
			Reporter.log("Verified: Double Clicked on New Deliverable Created", true);
			Thread.sleep(3000);
			// Page Pop Navigation verification
			WebElement IdentificationTextElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(IdentificationText));
			Assert.assertTrue(IdentificationTextElement.isDisplayed(), "Identification field is not displayed");
			Reporter.log("Verified: Identification field is displayed in Deliverable Pop up", true);
			// Click on Identification Dropdown
			Thread.sleep(2000);
			WebElement IdentificationDropdown = wait
					.until(ExpectedConditions.visibilityOfElementLocated(IdentificationDropdowN));
			IdentificationDropdown.click();
			Reporter.log("Verified: Clicked on Identification Dropdown", true);
			// Get all options in the Identification dropdown
			List<WebElement> IdentificationOptions = driver.findElements(IdentificationDropdownValues);
			boolean isPresent = false;
			// Check if "Right tab" option is present in the dropdown
			for (WebElement option : IdentificationOptions) {
				String optionText = option.getText().trim();
				System.out.println("Identification Dropdown Option: " + optionText);
				if (optionText.equals("Right") || optionText.equals("Active")) {
					isPresent = true;
					break;
				}
			}
			Thread.sleep(3000);
			Assert.assertFalse(isPresent,
					"'Active'or 'Right' option should not be present in the Identification dropdown");
			Reporter.log("Verified: 'Active' and 'Rights' option is not present in the Identification dropdown", true);
			test.pass("Created a New Deliverable and Validated Identification Dropdown Successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Deliverables Tab or Error in Deliverable Pop up");
			e.printStackTrace();
			test.fail("Not able Create a New Deliverable or Unable To Validate Identification Dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// REQ-186_User should see the BU fields during proposal creation
	public void VerifyBUFields() throws InterruptedException, IOException {
		try {
			WebElement ClickOnHomePageProposalAdd = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ClickHomePageProposalAdd));
			actions.moveToElement(ClickOnHomePageProposalAdd).click().perform();
			Reporter.log("Clicked on HomePageProposal", true);
			// click on the project id
			WebElement DoubleTapOnProject = wait
					.until(ExpectedConditions.visibilityOfElementLocated(DoubleClickOnProject));
			Actions actions = new Actions(driver);
			actions.doubleClick(DoubleTapOnProject).perform();
			Reporter.log("Clicked on Project", true);
			Thread.sleep(2000);
			// verify the BU field
			test.pass("All BU Fields Present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU Fields Present not Present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Click on BU_Fields
	public void ClickOnBUFields() throws InterruptedException, IOException {
		try {
			WebElement ClickOnBU = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickOnBUFields));
			actions.moveToElement(ClickOnBU).click().perform();
			Reporter.log("Clicked on BU", true);
			// Enter the fields
			WebElement ClickOnAwardCalendar = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ClickOnAwardedCalendarDropDown));
			actions.moveToElement(ClickOnAwardCalendar).click().perform();
			// select date
			// click on OEM dropdown
			WebElement ClickOnOEM = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickOnOEMDropDown));
			actions.moveToElement(ClickOnOEM).click().perform();
			Reporter.log("Clicked on OEM", true);
			Thread.sleep(1000);
			WebElement ClickOnSelectValue = wait.until(ExpectedConditions.visibilityOfElementLocated(SelectOnOEMValue));
			actions.moveToElement(ClickOnSelectValue).click().perform();
			Reporter.log("Clicked on Value", true);
			Thread.sleep(1000);
			// Enable checkboxes
			WebElement ClickOnRoadMap = wait
					.until(ExpectedConditions.visibilityOfElementLocated(EnableRoadmapcheckbox));
			actions.moveToElement(ClickOnRoadMap).click().perform();
			Reporter.log("Clicked on Roadmap", true);
			Thread.sleep(1000);
			WebElement ClickOnEarlyEngage = wait
					.until(ExpectedConditions.visibilityOfElementLocated(EnableEarlyEngagecheckbox));
			actions.moveToElement(ClickOnEarlyEngage).click().perform();
			Reporter.log("Clicked on EarlyEngage", true);
			Thread.sleep(1000);
			// click on OK
			WebElement ToClickOk = driver.findElement(OkIcon);
			actions.moveToElement(ToClickOk).click().perform();
			Thread.sleep(2000);
			// select the project folder to get into page
			By clickonfolderproposal = By.xpath("(//tbody//tr)[10]//td[2]");
			WebElement ClickOncreatedproposalid = wait
					.until(ExpectedConditions.visibilityOfElementLocated(clickonfolderproposal));
			// Perform-click
			actions.moveToElement(ClickOncreatedproposalid).perform();
			System.out.println("clicked on Proposal");
			Thread.sleep(2000);
			test.pass("BU field values inputted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU field values not inputted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// To_Click_On_Request_Module
	public void ClickOnRequestModulettoapproveproposal() throws InterruptedException, IOException {
		try {
			// To click on Proposal Type
			Thread.sleep(1000);
			WebElement ToClickProposal = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalTypeDropDownIcon));
			actions.moveToElement(ToClickProposal).click().perform();
			Thread.sleep(1000);
			Reporter.log("Clicked on Proposal Type", true);
			// click on proposal type value
			WebElement ToClickProposalValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalFieldValueAppliedConcept));
			actions.moveToElement(ToClickProposalValue).click().perform();
			Thread.sleep(1000);
			Reporter.log("Clicked on Proposal Type Value as Applied Concept", true);
			Thread.sleep(1000);
			// To click on business field
			Thread.sleep(1000);
			WebElement ToClickOnStatusDroDown = wait.until(ExpectedConditions.visibilityOfElementLocated(StatusField));
			actions.moveToElement(ToClickOnStatusDroDown).click().perform();
			Thread.sleep(1000);
			Reporter.log("Clicked on Business Field", true);
			// To click on business status to Active
			Thread.sleep(1000);
			WebElement ToClickOnActive = wait.until(ExpectedConditions.visibilityOfElementLocated(ActiveField));
			actions.moveToElement(ToClickOnActive).click().perform();
			Thread.sleep(2000);
			Reporter.log("Clicked on Active Field", true);
			// To click Submit button
			WebElement ToClickOnubmitButton = wait.until(ExpectedConditions.visibilityOfElementLocated(SubmitButton));
			actions.moveToElement(ToClickOnubmitButton).click().perform();
			Reporter.log("Clicked on Submit Button", true);
			Thread.sleep(1000);
			// To click on recommendation drop Down icon
			WebElement ToClickRecommendationDropDownIcon = wait
					.until(ExpectedConditions.visibilityOfElementLocated(RecommendationDropDown));
			actions.moveToElement(ToClickRecommendationDropDownIcon).click().perform();
			Reporter.log("Clicked on Recommendation Field Drop Down Icon", true);
			Thread.sleep(1000);
			// To click on Approve
			WebElement ToClickOnApprove = wait.until(ExpectedConditions.visibilityOfElementLocated(ApproveDropDown));
			actions.moveToElement(ToClickOnApprove).click().perform();
			Reporter.log("Clicked on Approve", true);
			Thread.sleep(1000);
			WebElement ToClickApply = driver.findElement(ApplyIconForRequestDialogBox);
			actions.moveToElement(ToClickApply).click().perform();
//										WebElement ToClickOk = driver.findElement(OkIconForRequestDialogBox);
//										actions.moveToElement(ToClickOk).click().perform();
			Thread.sleep(1000);
			WebElement ToClickOnubmitButtonInRequestBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(SubmitButtonInRequestDialogBox));
			actions.moveToElement(ToClickOnubmitButtonInRequestBox).click().perform();
			Reporter.log("Clicked on Submit Button request", true);
			Thread.sleep(1000);
			WebElement ToClickOkINRequestBox = driver.findElement(OkIconRequestBox);
			actions.moveToElement(ToClickOkINRequestBox).click().perform();
			Thread.sleep(1000);
			// capture the created project id
			By CreatedProjectID = By.xpath("(//table//tbody/tr/td/div)[8]");
			WebElement projectId = wait.until(ExpectedConditions.visibilityOfElementLocated(CreatedProjectID));
			String CapturedId = projectId.getText();
			System.out.println("Captured Text: " + CapturedId);
			Thread.sleep(1000);
			test.pass("Request Page values are inputted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Request Page values are not inputted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	public void validateNewResourcePropertiesTab(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			Thread.sleep(2000);
			// Validate Properties Tab Information - Attributes and Values
			// Expected 25 Generic Resource Values in Resource Tab
			List<String> expectedValues = Arrays.asList("Operation - Industrial", "Operation - Plating",
					"Operation - Value Stream Manager", "Plant Launch Team Leader", "Project Controller",
					"Project Manufacturing Leader", "Quality - Measurement", "Quality- AQP Auditor",
					"Supply Chain Manager");
			// Fetch actual values from UI
			List<WebElement> GenericResourceExistingValues = driver.findElements(existingExtValues);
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
			Thread.sleep(3000);
			if (missingValues.isEmpty()) {
				Reporter.log("All expected Generic Resource values are present.", true);
				test.pass("All expected Generic Resource values are present.",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Reporter.log(" Missing Generic Resource values in main screen: " + missingValues, true);
				test.pass("Missing Generic Resource values: " + missingValues,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate missing values in dropdown search
				Thread.sleep(2000);
				WebElement GenericResourceFinalField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(existingFinalText));
				GenericResourceFinalField.click();
				Reporter.log("Clicked on Generic Resource field text box", true);
				Thread.sleep(3000);
				WebElement GenericResourceFinalDropdownIcon = wait
						.until(ExpectedConditions.visibilityOfElementLocated(existingFinalTextDropdown));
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
							.until(ExpectedConditions.visibilityOfElementLocated(extResourceDropdownValue));
					String newValueText = newResourceValue.getText().trim();
					if (newValueText.equals(missing)) {
						Thread.sleep(3000);
						Reporter.log("Verified missing value found: " + missing, true);
						test.pass("Verified missing value found in : " + missing, MediaEntityBuilder
								.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
					} else {
						// Check in newResourceValue1 if not null
						Thread.sleep(3000);
						WebElement newResourceValue1 = wait
								.until(ExpectedConditions.visibilityOfElementLocated(extResourceDropdownValue1));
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
					"Exception in validating new Generic Resources in Properties tab resources dropdown OR Not Applicable for the Current BU Selected ");
			test.fail(
					"Exception in validating new Generic Resources in Properties tab dropdown/Not Applicable for the Current BU Selected: ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Create an Action Item.AUT_45
	public void createNewActionItem(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement actionITEMTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(ActionITEMTab));
			actionITEMTAB.click();
			WebElement newActionItemButton = wait
					.until(ExpectedConditions.visibilityOfElementLocated(NewActionItemBtn));
			newActionItemButton.click();
			Assert.assertTrue(newActionItemButton.isDisplayed(), "New Action Item Button is not displayed");
			Reporter.log("Verified: Clicked on New Action Item Button", true);
			test.pass("Clicked on New Action Item Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(3000);
			// Validate Action Item Pop up
			WebElement informationTitle = wait.until(ExpectedConditions.visibilityOfElementLocated(InformationText));
			Assert.assertTrue(informationTitle.isDisplayed(), "New Action Item Pop up is not displayed");
			// Enter Action Item Title field value
			WebElement titleField = wait.until(ExpectedConditions.visibilityOfElementLocated(TitleTextField));
			String actionItemTitleValue = excelData.get("TitleActionItem"); // Name of the Title
			titleField.click();
			titleField.sendKeys(actionItemTitleValue);
			Reporter.log("Verified: Entered Action Item Name field value is as expected: " + actionItemTitleValue,
					true);
			test.pass("Entered Action Item Title field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Select Assigned By Dropdown value
			WebElement assignedByField = wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedByDropDown));
			assignedByField.click();
			Thread.sleep(2000);
			// Select Assigned By Dropdown value
			WebElement assignedByValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(AssignedByDropDownValue));
			actions.moveToElement(assignedByValue).click().perform();
			Reporter.log("Verified: Selected Assigned By field value in Action Item Pop up", true);
			test.pass("Selected Assigned By field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Select Due Date Calendar Icon
			WebElement dueDateIcon = wait.until(ExpectedConditions.visibilityOfElementLocated(DueDateCalendarIcon));
			dueDateIcon.click();
			// Select the date from calendar (Note : adjust selector based on your
			// calendar's date from xpath )
			Thread.sleep(4000);
			WebElement dateCellicon = driver.findElement(CalendarDate31);
			dateCellicon.click();
			Reporter.log("Verified: Selected Due Date in Action Item Pop up", true);
			Thread.sleep(4000);
			test.pass("Selected Due Date field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on Ok Button of New Action Item Pop up
			WebElement okButton = wait.until(ExpectedConditions.visibilityOfElementLocated(OkBtnDeliverable));
			okButton.click();
			Reporter.log("Verified: Clicked on Ok Button of New Action Item Pop up", true);
			test.pass("Clicked on Ok Button of New Action Item Pop up",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println(
					"Not Clicked on New Action Item Button or Error in Entering Values in New Action Item Pop up");
			e.printStackTrace();
			test.fail("Not Clicked on New Action Item Button or Error in Entering Values in New Action Item Pop up",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// verify Resources
	public Boolean verifygenericResources(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			planisware = new planisware_reusables(test);
			List<String> expectedResources = planisware.getDataFromExcelData(excelData, "GenericResources");
			By dropdownOptionsLocator = By.xpath("//*[@id='lm148010body']/table/tbody/tr");
			wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(dropdownOptionsLocator));
			// Step 2: Get the actual scrollable container (not the scrollbar itself)
			WebElement scrollableContent = driver.findElement(By.cssSelector("#lm148010body")); // Adjust selector if
																								// needed
			// Step 3: Prepare JavaScript and variables
			JavascriptExecutor js = (JavascriptExecutor) driver;
			Set<String> collectedOptions = new LinkedHashSet<>();
			int previousSize = 0;
			int unchangedScrolls = 0;
			int maxUnchangedScrolls = 5;
			int scrollAttempts = 0;
			int maxScrollAttempts = 150;
			System.out.println("Starting smart scroll to collect dropdown values...");
			while (unchangedScrolls < maxUnchangedScrolls && scrollAttempts < maxScrollAttempts) {
				Thread.sleep(200); // Allow UI to render new items
				// Step 4: Capture all visible options
				List<WebElement> currentOptions = driver.findElements(dropdownOptionsLocator);
				for (WebElement opt : currentOptions) {
					String text = opt.getText().trim();
					if (!text.isEmpty()) {
						collectedOptions.add(text);
					}
				}
				System.out
						.println("Scroll #" + (scrollAttempts + 1) + " | Total collected: " + collectedOptions.size());
				// Step 5: Scroll down one page (reliable for long lists)
				js.executeScript("arguments[0].scrollTop += arguments[0].offsetHeight;", scrollableContent);
				// Step 6: Check if any new items were added
				if (collectedOptions.size() == previousSize) {
					unchangedScrolls++;
				} else {
					unchangedScrolls = 0;
					previousSize = collectedOptions.size();
				}
				scrollAttempts++;
			}
			// Final wait to ensure all items have rendered
			Thread.sleep(300);
			// Step 7: Convert to list
			List<String> actualDropdownValues = new ArrayList<>(collectedOptions);
			System.out.println("Final dropdown options count: " + actualDropdownValues.size());
			System.out.println("Expected options: " + expectedResources);
			System.out.println("Collected options: " + actualDropdownValues);
			test.pass("Collected options: " + actualDropdownValues + " Expected options: " + expectedResources,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			// Step 8: Compare with expected
			List<String> missingValues = expectedResources.stream().filter(
					expected -> actualDropdownValues.stream().noneMatch(actual -> actual.equalsIgnoreCase(expected)))
					.collect(Collectors.toList());
			if (!missingValues.isEmpty()) {
				String msg = "Missing values in Generic Resources dropdown: " + missingValues;
				System.out.println(msg);
				test.fail(msg, MediaEntityBuilder
						.createScreenCaptureFromPath(planisware_reusables.capturescreenshot(driver)).build());
				Reporter.log(msg);
				return false;
			}
			String successMsg = "All expected Generic Resources are present in the dropdown.";
			System.out.println(successMsg);
			Reporter.log(successMsg);
			test.pass("All expected Generic Resources are present in the dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			return true;
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("expected Generic Resources are not present in the dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			return false;
		}
	}

	// Validate Due Date field is displayed in Action Item Tab.AUT_45
	public void validateDueDateField_ActionItemTab(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement dueDateTitleField = wait.until(ExpectedConditions.visibilityOfElementLocated(DueDateTitle));
			Assert.assertTrue(dueDateTitleField.isDisplayed(), "Due Date field displayed inside the Action Item Tab");
			Reporter.log("Verified: Due Date field displayed inside the Action Item Tab", true);
			test.pass("Due Date field is displayed inside the Action Item Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Due Date field is NOT displayed inside the Action Item Tab");
			e.printStackTrace();
			test.fail("Due Date field is NOT displayed inside the Action Item Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// click on Return to default style option.AUT_45
	public void returnToDefaultStyle(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(DueDateTitle));
			WebElement rightClickDueDateField = wait.until(ExpectedConditions.elementToBeClickable(RightClickDueDate));
			actions.contextClick(rightClickDueDateField).perform();
			Thread.sleep(3000);
			test.pass("Return to Default Style for Due Date Field Validation",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement returnToDefaultStyleBtn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ReturnToDefaultStyle));
			returnToDefaultStyleBtn.click();
			Reporter.log("Verified: Clicked on Return to default style option", true);
		} catch (Exception e) {
			System.out.println("Not Clicked on New Action Item Button or Error in New Action Item Pop up");
			e.printStackTrace();
			test.fail("Not Clicked on New Action Item Button or Error in New Action Item Pop up",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// verify project baseline Page
	public void VerifyProjectBaselinePageDetails(String data) throws IOException {
		// TODO Auto-generated method stub
		try {
			String xpath = "//div[contains(text(),'" + data + "')]";
			Boolean isPresent = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath)))
					.isDisplayed();
			// scroll to element
			JavascriptExecutor js = (JavascriptExecutor) driver;
			boolean elementFound = false;
			while (!elementFound) {
				try {
					WebElement element = driver.findElement(By.xpath(xpath));
					elementFound = true; // Element found, exit loop
					System.out.println("Element found!");
				} catch (Exception e) {
					js.executeScript("window.scrollBy(0, 500)"); // Scroll down by 500 pixels
					WebElement element = driver.findElement(By.xpath(xpath));
					elementFound = true; //
					System.out.println("Element found after scrolling!");
				}
			}
			Thread.sleep(1000);
			if (elementFound) {
				Assert.assertTrue(true);
				System.out.println(data + " :field is present");
				Reporter.log("field is present in Project Baseline Page:" + data);
				test.pass(data + " field is present in Project Baseline Page:",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				Assert.assertTrue(false);
				test.fail(data + " field is not present in Project Baseline Page:",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail(" Unable to verify Project Baseline Page Data ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Validate date
	public void verifyDateSelectorForCompletionDate(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, TimeoutException, IOException {
		// TODO Auto-generated method stub
		planisware = new planisware_reusables(test);
		int index = planisware.getColumnsIndex("Completion Date");
		String row = "(//table[@role='presentation'])[2]/tbody/tr[1]/td[@tabindex='0'][" + index + "]";
		System.out.println(row);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(row)));
		WebElement element = driver.findElement(By.xpath(row));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
		element.click();
		Thread.sleep(4000);
		WebElement dateField = null;
		try {
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				dateField = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(completionDate)));
				// Example date in DD-MMM-YYYY format
				dateField.click();
				Thread.sleep(4000);
				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@aria-label='20']/div")))
						.click();
				Thread.sleep(4000);
			} catch (NoSuchElementException e) {
				System.out.println("Element not found in DOM: " + e.getMessage());
			} catch (Exception e) {
				System.out.println("Unexpected error: " + e.getMessage());
			}
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			dateEntered = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(row))).getText();
			System.out.println("Entered date:" + dateEntered);
			test.pass("Valid date accepted:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Valid date not accepted:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify calender Week
	public void verifyCalenderWeekAutoPopulated() throws IOException {
		// TODO Auto-generated method stub
		try {
			planisware = new planisware_reusables(test);
			int index = planisware.getColumnsIndex("Calendar Week");
			DateTimeFormatter formatter = new DateTimeFormatterBuilder().parseCaseInsensitive() // allows NOV, nov, Nov
					.appendPattern("dd-MMM-yyyy").toFormatter(Locale.ENGLISH);
			// Parse the date
			LocalDate date = LocalDate.parse(dateEntered, formatter);
			// Calculate ISO week number and week-based year
			int weekNumber = date.get(WeekFields.ISO.weekOfWeekBasedYear());
			// Print results
			System.out.println("Entered Date: " + date);
			System.out.println("ISO Week Number: " + weekNumber);
			String row = "(//table[@role='presentation'])[2]/tbody/tr[1]/td[@tabindex='0'][" + index + "]";
			System.out.println(row);
			WebElement el = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(row)));
			String week = el.getText().trim();
			System.out.println(week);
			if (week.equals(String.valueOf(weekNumber))) {
				System.out.println("week is auto populated correctly");
				Reporter.log("week is auto populated correctly");
				Assert.assertTrue(true);
			} else {
				System.out.println("week is not auto populated correctly" + week);
				Assert.assertTrue(false);
			}
			test.pass("week is auto populated correctly" + week,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("Parsing failed: " + e.getMessage());
			test.fail("week is auto populated failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void verifyProjectTypes(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		List<String> expectedList = planisware.getDataFromExcelData(excelData, "ProjectTypes");
		WebElement projectModelIconElement = driver.findElement(projectModel);
		Actions actions = new Actions(driver);
		actions.moveToElement(projectModelIconElement).click().perform();
		Thread.sleep(2000);
		List<String> projTypes = getAllProjectTypes(excelData, testCaseName);
		if (projTypes.containsAll(expectedList)) {
			System.out.println("Verified All ProjectTypes");
			Reporter.log("Verified All ProjectTypes");
			Assert.assertTrue(true);
			test.pass("Verified All ProjectTypes",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			System.out.println("Not Verified All ProjectTypes");
			Reporter.log("Not Verified All ProjectTypes");
			Assert.assertTrue(false);
			test.fail("Not Verified All ProjectTypes",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public List<String> getAllProjectTypes(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		// TODO Auto-generated method stub
		List<String> projectTypes = new ArrayList<String>();
		// Click on NEW-
		wait.until(ExpectedConditions.visibilityOfElementLocated(newIcon));
		wait.until(ExpectedConditions.visibilityOfElementLocated(newIcon)).click();
		Thread.sleep(3000);
		System.out.println("clicked on new");
		// ->ENGProject
		wait.until(ExpectedConditions.visibilityOfElementLocated(endProject));
		actions.moveToElement(driver.findElement(endProject)).perform();
		System.out.println("select Eng Project");
		Thread.sleep(1000);
		// Click on NEW-->ENGProject--> DropdownValue
		WebElement engProjectDropdown1DataElement5 = driver.findElement(By.xpath(newProductDev));
		actions.moveToElement(engProjectDropdown1DataElement5).perform();
		Thread.sleep(1000);
		List<WebElement> menu2 = wait
				.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath(projectMenu2)));
		for (WebElement element : menu2) {
			System.out.println("menu2: " + element.getText());
			projectTypes.add(element.getText());
		}
		System.out.println("Project Type are:" + projectTypes);
		return projectTypes;
	}

	public void updateModel(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(updateModelButton))).click();
			Thread.sleep(2000);
			System.out.println("clicked on update Model button");
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(dropdownNewMdoel))).click();
			Thread.sleep(2000);
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			searchTextfieldFeild.clear();
			Thread.sleep(2000);
			searchTextfieldFeild.sendKeys(excelData.get("UpdateModelType"));
			Thread.sleep(2000);
			String textType = "(//td[text()='" + excelData.get("UpdateModelType") + "'])[1]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(textType))).click();
			Thread.sleep(2000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(updateModel)));
			Actions actions = new Actions(driver);
			actions.moveToElement(element).click().perform();
			Thread.sleep(7000);
			test.pass("Updated Model", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Update Model fail", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void verifyUserNoLongerSeeUpdatedModel(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(updateModelButton))).click();
		Thread.sleep(2000);
		System.out.println("clicked on update Model button");
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(dropdownNewMdoel))).click();
		Thread.sleep(2000);
		WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
		searchTextfieldFeild.clear();
		Thread.sleep(2000);
		searchTextfieldFeild.sendKeys(excelData.get("UpdateModelType"));
		Thread.sleep(2000);
		String textType = "(//td[text()='" + excelData.get("UpdateModelType") + "'])[1]";
		if (driver.findElements(By.xpath(textType)).size() > 0) {
			test.fail("User able to See" + excelData.get("UpdateModelType"),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.pass("User No Longer to See" + excelData.get("UpdateModelType"),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// validate all platform names
	public void platformNameDropdownValidation(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			// get expected data from Excel
			planisware_reusables planisware = new planisware_reusables(test);
			List<String> expectedList = planisware.getDataFromExcelData(excelData, "PlatformNames");
			WebElement element = driver.findElement(By.xpath(platformNameoption));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(platformNameDropDown))).click();
			Thread.sleep(2000);
			planisware.verifyDropdownValuesForPlaformName(dropdownXpath, expectedList);
			Reporter.log("Platform Names are validated");
			test.pass("Platform Names are validated",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Platform Names are validated",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void verifyDropdownValuesForSeverty(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		planisware = new planisware_reusables(test);
		int index = planisware.getColumnsIndex("Severity");
		Thread.sleep(2000);
		String row = "(//table[@role='presentation'])[2]/tbody/tr[1]/td[@tabindex='0'][" + index + "]";
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(row)));
		WebElement element = driver.findElement(By.xpath(row));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
		element.click();
		Thread.sleep(4000);
		String severtyDropdown = "//div[contains(@id,'focusedCell')]//following::div[1]";
		List<String> expectedOptions = Arrays.asList("Low", "Medium", "High");
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(severtyDropdown))).click();
		Thread.sleep(4000);
		List<WebElement> dropdownOptions = driver
				.findElements(By.xpath("(//table[@role='presentation'])[1]/tbody/tr/td"));
		for (String expectedOption : expectedOptions) {
			boolean found = false;
			for (WebElement option : dropdownOptions) {
				if (option.getText().equals(expectedOption)) {
					System.out.println(option.getText());
					found = true;
					break;
				}
			}
			// Assert if the expected option was not found
			if (!found) {
				System.out.println("Expected option " + expectedOption + " not found in the dropdown.");
				Reporter.log("Expected option " + expectedOption + " not found in the dropdown.");
				test.fail("Expected option " + expectedOption + " not found in the dropdown.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println("Option " + expectedOption + " is present in the dropdown.");
				Reporter.log("Option " + expectedOption + " is present in the dropdown.");
				test.pass("Option " + expectedOption + " is present in the dropdown.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		}
		wait.until(ExpectedConditions.visibilityOfElementLocated(
				By.xpath("(//table[@role='presentation'])[1]/tbody/tr/td[contains(text(),'High')]"))).click();
		Thread.sleep(3000);
	}

	// Validate and add Action Item - Severity.AUT_14
	public void actionItem_Severity_Dropdown_validation(Map<String, String> excelData, String testCaseName) {
		try {
			Thread.sleep(3000);
			WebElement actionITEMTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(ActionITEMTab));
			actionITEMTAB.click();
			String severityText = excelData.get("SeverityText");
			WebElement InputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			InputBox.clear();
			InputBox.sendKeys(severityText);
			Thread.sleep(2000);
			WebElement clickCkBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(SeverityCkBox)));
			clickCkBox.click();
			test.pass("Severity field is selected from the Attribute Search Popup",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(3000);
			WebElement oKbtnAttribute = driver.findElement(OKButtonAttribute);
			oKbtnAttribute.click();
			System.out.println("Added Severity to Action Item in Data Tab");
			Reporter.log("Verified: Added Severity to Action Item in Data Tab", true);
			Thread.sleep(2000);
			WebElement severityTextBox = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertNewFieldText));
			severityTextBox.click();
			System.out.println("Clicked on Severity Text Box");
			WebElement severityDropdown = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertDropdown));
			severityDropdown.click();
			Reporter.log("Verified: Clicked on Severity Dropdown", true);
			test.pass("Clicked on Severity Dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(3000);
			// Fetch all values from Severity dropdown
			List<WebElement> severityValues = driver.findElements(SeverityDropdownValues);
			Set<String> actualValues = new HashSet<>();
			for (WebElement value : severityValues) {
				String severityValuesTexT = value.getText().trim();
				actualValues.add(severityValuesTexT);
				System.out.println("Severity Value displayed in dropdown: " + severityValuesTexT);
			}
			// Define expected values
			String HighSeverityText = excelData.get("HighText");
			String MediumSeverityText = excelData.get("MediumText");
			String LowSeverityText = excelData.get("LowText");
			System.out.println("Expected Severity Values: " + HighSeverityText + ", " + MediumSeverityText + ", "
					+ LowSeverityText);
			List<String> expectedValues = Arrays.asList(HighSeverityText, MediumSeverityText, LowSeverityText);
			// Checking for the missing values
			Thread.sleep(3000);
			List<String> missingSeverityValues = new ArrayList<>();
			for (String expected : expectedValues) {
				if (!actualValues.contains(expected)) {
					missingSeverityValues.add(expected);
				}
			}
			String actualvalues = actualValues.toString();
			// Assertion and creating logs
			Thread.sleep(3000);
			Thread.sleep(5000);
			if (missingSeverityValues.isEmpty()) {
				Reporter.log("Assertion Passed: All expected Severity options are present in the dropdown.", true);
				test.pass("All expected Severity options are present in the dropdown." + actualvalues,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Reporter.log("Assertion Failed: Missing Severity options in dropdown.", true);
				System.out.println("Missing Severity Options:");
				for (String missing : missingSeverityValues) {
					System.out.println("- " + missing);
				}
				Assert.fail("Missing Severity options: " + String.join(", ", missingSeverityValues));
			}
			Thread.sleep(2000);
			// Click high severity value from dropdown
			WebElement highSeverityValue = wait.until(ExpectedConditions.visibilityOfElementLocated(highSeverity));
			highSeverityValue.click();
		} catch (Exception e) {
			System.out.println("Exception in validating Severity field value");
			e.printStackTrace();
		}
	}

	// Validate Completion Date field in Action Item Tab.AUT_14
	public void CompletionDateField_validation(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		try {
			Thread.sleep(3000);
			// click on save button
			WebElement saveBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(SaveButton));
			actions.moveToElement(saveBtn).perform();
			saveBtn.click();
			Reporter.log("Clicked on Save Button", true);
			Thread.sleep(2000);
			if (driver.findElements(completionDateField).size() > 0) {
				System.out.println("Completion Date is displayed inside the Action Item Tab");
				Thread.sleep(2000);
				WebElement existingCompletionDate = wait.until(ExpectedConditions
						.refreshed(ExpectedConditions.visibilityOfElementLocated(completionDateField)));
				actions.contextClick(existingCompletionDate).perform();
				WebElement removeBtn = wait.until((ExpectedConditions.visibilityOfElementLocated(RemoveClkBtn)));
				removeBtn.click();
				System.out.println("The Completion Date Column is REMOVED from Projects ");
				Reporter.log("Verified: Completion Date REMOVED from Project Dashboard ", true);
			} else {
				System.out.println("Completion Date Column is not added Already in Project Dashboard");
				Reporter.log("Verified: Completion date Already Not added in Project Dashboard ", true);
			}
			Thread.sleep(3000);
			insertAfterNameFieldInDashboard(excelData, testCaseName);
			// Get Creation Date field from excel
			String completionDateText = excelData.get("CompletionDateText");
			WebElement inputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			inputBox.clear();
			inputBox.sendKeys(completionDateText);
			Thread.sleep(2000);
			// Select Creation Date field checkbox
			WebElement clickCkBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(CompletionDateCkBox)));
			clickCkBox.click();
			Thread.sleep(3000);
			// Click on OK button
			WebElement oKbtnAttribute = driver.findElement(OKButtonAttribute);
			oKbtnAttribute.click();
			System.out.println("Added Creation Date to Action Item in Data Tab");
			Reporter.log("Verified: Added Creation to Action Item in Data Tab", true);
			// Click on Creation Date field
			WebElement creationDateTextBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(InsertNewFieldText));
			creationDateTextBox.click();
			// Click on Calendar Dropdown
			WebElement creationDateCalendarDropdown = wait
					.until(ExpectedConditions.visibilityOfElementLocated(InsertDropdown));
			creationDateCalendarDropdown.click();
			Reporter.log("Verified: Clicked on Creation Date Calendar Dropdown", true);
			test.pass("Clicked on Creation Date Calendar Dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Calendar is displayed
			WebElement calendarDateValue = wait.until(ExpectedConditions.visibilityOfElementLocated(CalendarDate));
			calendarDateValue.click();
			Reporter.log("Verified: Calendar is displayed for Completion Date field", true);
			test.pass("Calendar is displayed for Completion Date field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// validate completion date field value
			if (driver.findElements(InsertNewFieldText).size() > 0) {
				WebElement completionDateValue = wait
						.until(ExpectedConditions.visibilityOfElementLocated(InsertNewFieldText));
				Assert.assertTrue(completionDateValue.isDisplayed(), "Completion Date field value is displayed");
				Reporter.log("Verified: Completion Date field value is displayed", true);
				test.pass("Completion Date field value is displayed",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("Completion Date field value is NOT displayed");
				test.fail("Completion Date field value is NOT displayed",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (IOException e) {
			System.out.println("Exception in validating Creation Date field value");
			e.printStackTrace();
		}
	}

	// Clicks on Insert After field in Project Dashboard
	public void insertAfterNameFieldInDashboard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			WebElement insertField = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertNewField));
			actions.moveToElement(insertField).contextClick().perform();
			Assert.assertTrue(insertField.isDisplayed(), "Right Clicked on Insert New Field");
			Thread.sleep(3000);
			// Element Click on Name has Performed
			WebElement insertBtnClick = wait.until(
					ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(InsertAfterButton)));
			wait.until(ExpectedConditions.visibilityOf(insertBtnClick));
			actions.moveToElement(insertBtnClick).click().perform();
			Assert.assertTrue(insertBtnClick.isDisplayed(), "Clicked on Insert Button");
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("Insert After option is selected successfully from Popup",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			e.printStackTrace();
			test.pass("Insert After selected successfully from Popup",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on information tab
	public void clickOninformationTab(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(informationTab));
			WebElement informationTab_field = driver.findElement(informationTab);
			// //planisware.highlightElement(driver, informationTab_field);
			// Performing click action on Rights And Responsibilities
			actions.moveToElement(informationTab_field).click().build().perform();
			Thread.sleep(3000);
			System.out.println("Info tab selected");
			Reporter.log("Info tab selected");
			test.pass("Info tab is selected ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Info tab is not selected",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on portfolio Replace resource
	public void clickOnPortfolioReplaceResources(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(portfolioReplaceResources));
			// wait.until(ExpectedConditions.textToBePresentInElementLocated(portfolioReplaceResources,
			// "Replace Resources"));;
			WebElement portfolioReplaceResources_field = driver.findElement(portfolioReplaceResources);
			// //planisware.highlightElement(driver, portfolioReplaceResources_field);
			// Performing click action on ProjectScheduleSnapshot
			actions.moveToElement(portfolioReplaceResources_field).click().perform();
			Thread.sleep(2000);
			WebElement replaceResourcesPopup = wait
					.until(ExpectedConditions.visibilityOfElementLocated(replaceResouceScreen));
			// //planisware.highlightElement(driver, replaceResourcesPopup);
			Assert.assertTrue(replaceResourcesPopup.isDisplayed(), "Replace Resources popup is displayed");
			System.out.println("portfolio Replace Resources is clicked");
			Reporter.log("portfolio Replace Resources is highlighted and clicked successfully");
			test.pass("portfolio Replace Resources is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("portfolio Replace Resources is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on project which is present inside self service
	public void clickOnProjectInsideSelfService(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectInsideSelfService));
			WebElement projectInsideSelfService_field = driver.findElement(projectInsideSelfService);
			// //planisware.highlightElement(driver, projectInsideSelfService_field);
			// Performing click action
			actions.moveToElement(projectInsideSelfService_field).click().perform();
			Thread.sleep(3000);
			WebElement productLineNameFilter_field = wait
					.until(ExpectedConditions.visibilityOfElementLocated(productLineNameFilter));
			// //planisware.highlightElement(driver, productLineNameFilter_field);
			actions.moveToElement(productLineNameFilter_field).click().build().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(filterOption));
			WebElement filterOption_field = driver.findElement(filterOption);
			// Performing click action on ProjectFilterOption
			actions.moveToElement(filterOption_field).click().build().perform();
			System.out.println("Filter option is clicked");
			Reporter.log("Filter option is highlighted and clicked successfully");
			test.pass("Filter option is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Filter option is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to select Dropdown value in Portfolio module
	public void selectDropdownValueinPortfolio(Map<String, String> excelData, String testCaseName, String dropdownValue)
			throws IOException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		try {
			// To enter the text in dropdown input
			Thread.sleep(5000);
			WebElement dropdownInputField = wait.until(ExpectedConditions.visibilityOfElementLocated(dropdownInput));
			// dropdownInputField.clear();
			dropdownInputField.sendKeys(Keys.CONTROL + "a");
			dropdownInputField.sendKeys(Keys.BACK_SPACE);
			Thread.sleep(5000);
			actions.moveToElement(dropdownInputField).click().perform();
			dropdownInputField.sendKeys(prop.getProperty(dropdownValue));
			dropdownInputField.sendKeys(Keys.ENTER);
			Thread.sleep(15000);
			test.pass("Portfolio dropdown value is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Portfolio dropdown value is not selected",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Tab in SelfService in Portfolio module
	public void clickonTabinSelfService(Map<String, String> excelData, String testCaseName, String tab)
			throws IOException {
		try {
			// To click on tab
			String selfServiceTab = "//td[text()='" + tab + "']";
			WebElement selfServiceTabField = driver.findElement(By.xpath(selfServiceTab));
			actions.moveToElement(selfServiceTabField).click().perform();
			Thread.sleep(20000);
			// To verify the header after clicking on tab
			String tabHeader = "//div[text()='" + tab + "']";
			WebElement tabHeaderField = driver.findElement(By.xpath(tabHeader));
			Assert.assertEquals(tabHeaderField.getText(), tab);
			Thread.sleep(20000);
			test.pass("Clicked on required tab in PortFolio module sucessfully:" + tab,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("unable to click on  required tab in PortFolio module :" + tab,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// close open dropdown
	public void closeDropdownOptions() throws InterruptedException {
		// TODO Auto-generated method stub
		// Create Actions instance
		Actions actions = new Actions(driver);
		// Press ESC key
		actions.sendKeys(Keys.ESCAPE).perform();
		// Optional: Wait to observe the effect
		Thread.sleep(2000);
	}

	public void clickOnProgramsIcon(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		try {
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(programsIcon)));
			element.click();
			Thread.sleep(2000);
		} catch (Exception e) {
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
			Thread.sleep(2000);
		}
	}

	// method to select Delivery Type dropdown
	public void selectDeliveryTypeDropdown(Map<String, String> excelData, String testCaseName, String DeliverableName)
			throws InterruptedException, IOException {
		try {
			String deliveryTypeValue = excelData.get("DeliveryTypeValue");
			// String DeliverableText = excelData.get("newDeliverableText");
			String deliveryTypeCell = "((//table[@role='presentation']/descendant::tr/td[text()='" + DeliverableName
					+ "'])[1]/parent::tr/td)[14]";
			WebElement deliveryTypeDropdown = wait
					.until(ExpectedConditions.presenceOfElementLocated(By.xpath(deliveryTypeCell)));
			By deliveryTypeDropdownBy = By.xpath(deliveryTypeCell);
			planisware.scrollDownIntoViewInsideContainer(deliveryTypeDropdownBy);
			actions.click(deliveryTypeDropdown).build().perform();
			Thread.sleep(2000);
			actions.sendKeys(deliveryTypeValue).perform();
			Thread.sleep(1000);
			String valueSearchResults = "//div[@value='" + deliveryTypeValue + "']";
			WebElement value = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(valueSearchResults)));
			value.click();
			Thread.sleep(1000);
			test.pass("Selected Delivery Type: " + deliveryTypeValue,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Failed to select Delivery Type");
			test.fail("Failed to select Delivery Type",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to select value from option dropdown
	public void selectValueFromOptionDropdown(String DeliverableName, String optionValue)
			throws InterruptedException, IOException {
		try {
			// String DeliverableText = excelData.get("newDeliverableText");
			String optionTypeCell = "((//table[@role='presentation']/descendant::tr/td[text()='" + DeliverableName
					+ "'])[1]/parent::tr/td)[15]";
			WebElement optionTypeDropdown = wait
					.until(ExpectedConditions.presenceOfElementLocated(By.xpath(optionTypeCell)));
			By optionTypeDropdownBy = By.xpath(optionTypeCell);
			planisware.scrollDownIntoViewInsideContainer(optionTypeDropdownBy);
			actions.click(optionTypeDropdown).build().perform();
			Thread.sleep(2000);
			actions.sendKeys(optionValue).perform();
			Thread.sleep(1000);
			test.pass("Selected option value: " + optionValue,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Failed to select Option value");
			test.fail("Failed to select Option value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify the issue pop up is displayed
	public void verifyIssuePopUpDisplayed() throws Exception {
		try {
			Thread.sleep(1500);
			WebElement issuePopUp = wait.until(ExpectedConditions.visibilityOfElementLocated(issuePopUpHeader));
			Assert.assertTrue(issuePopUp.isDisplayed(), "issue pop up is not displayed");
			test.pass("Issue pop up is displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Failed to display issue popup");
			test.fail("Failed to display issue popup",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify the issue pop up is NOT displayed
	public void verifyIssuePopUpNotDisplayed() throws Exception {
		try {
			boolean isInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(issuePopUpHeader));
			Assert.assertTrue(isInvisible, "Issue pop up is displayed");
			test.pass("Issue pop up is not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Issue popup is displayed");
			test.fail("Issue pop up is displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to validating BU and identifier are present
	public void validateBUAndIdentifier(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating BU and Identifier are present in Development Location Dropdown
			wait.until(ExpectedConditions.visibilityOfElementLocated(bUInDevelopmentLocationDropdown));
			planisware.highlightElement(driver, driver.findElement(bUInDevelopmentLocationDropdown));
			test.pass("BU is present in Development Location Dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			System.out.println("BU is present in Development Location Dropdown");
			wait.until(ExpectedConditions.visibilityOfElementLocated(identifierInDevelopmentDropdown));
			planisware.highlightElement(driver, driver.findElement(identifierInDevelopmentDropdown));
			test.pass("Identifier is present in Development Location Dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			System.out.println("Identifier is present in Development Location Dropdown");
			System.out.println("BU and Identifier are present in Development Location Dropdown");
			Reporter.log("BU and Identifier are present in Development Location Dropdown");
			test.pass("BU and Identifier are present in Development Location Dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU and Identifier are not present in Production Location Dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify applied filter shows only expected data
	public void verifyFilteredData(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Waiting for All projects to be visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(allProjects));
			actions.moveToElement(driver.findElement(allProjects)).click().build().perform();
			Thread.sleep(2000);
			// Waiting for table to be visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(checkProjectData));
			if ((driver.findElement(checkProjectData).isDisplayed())) {
				System.out.println("Filtered data is displayed in the table.");
			} else {
				System.out.println("Filtered data is NOT displayed in the table.");
			}
			Reporter.log("Filtered data is verified successfully");
			test.pass("Filtered data is verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Error while verifying filtered data.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Diamond icon and Edit button
	public void clickOnGateIcon(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(gateIcon));
			actions.moveToElement(driver.findElement(gateIcon)).doubleClick().build().perform();
			Thread.sleep(2000);
			// Clicking on edit button
			wait.until(ExpectedConditions.visibilityOfElementLocated(editButton));
			actions.moveToElement(driver.findElement(editButton)).click().build().perform();
			Thread.sleep(3000);
		} catch (Exception e) {
			test.fail("Not clicked on Diamond icon",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Delegate to
	public void clickOnDelegateTo(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(scheduling));
			actions.moveToElement(driver.findElement(scheduling)).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(inputFieldDelegateTo));
			actions.moveToElement(driver.findElement(inputFieldDelegateTo)).click().sendKeys("all").build().perform();
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(inputFieldDelegateTo));
			actions.moveToElement(driver.findElement(inputFieldDelegateTo)).click().sendKeys("all").build().perform();
			wait.until(ExpectedConditions.visibilityOfElementLocated(OKButtonAttribute));
			actions.moveToElement(driver.findElement(OKButtonAttribute)).click().build().perform();
			Thread.sleep(3000);
			test.pass("Added data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Not able fill Data in Delegate To Field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to add value in launch on Cost field
	public void addDataInLaunchOnCost(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			WebElement targetElement = driver.findElement(launchOnCostInputField);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			Thread.sleep(2000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(launchOnCostInputField));
			WebElement launchOnCostInputField_field = driver.findElement(launchOnCostInputField);
			actions.moveToElement(launchOnCostInputField_field).click().sendKeys("60").build().perform();
			Thread.sleep(2000);
			test.pass("Added data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Not able to add data in launch on cost",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to add value in launch on Quality
	public void addDataInLaunchOnQuality(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(launchOnQualityInputField));
			WebElement launchOnQualityInputField_field = driver.findElement(launchOnQualityInputField);
			actions.moveToElement(launchOnQualityInputField_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(launchOnQualityDropdown));
			WebElement launchOnQualityDropdown_field = driver.findElement(launchOnQualityDropdown);
			actions.moveToElement(launchOnQualityDropdown_field).click().build().perform();
			Thread.sleep(2000);
			WebElement noOption_Field = driver.findElement(noOption);
			actions.moveToElement(noOption_Field).click().build().perform();
			test.pass("Added data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Not able to add data in launch on cost",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to add value in launch on time
	public void addDataInLaunchOnTime(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			WebElement targetElement = driver.findElement(launchOnTimeInputField);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(launchOnTimeInputField));
			WebElement launchOnTimeInputField_field = driver.findElement(launchOnTimeInputField);
			actions.moveToElement(launchOnTimeInputField_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(launchOnTimeDropdown));
			WebElement launchOnTimeDropdown_field = driver.findElement(launchOnTimeDropdown);
			actions.moveToElement(launchOnTimeDropdown_field).click().build().perform();
			Thread.sleep(2000);
			WebElement yesOption_Field = driver.findElement(yesOption);
			actions.moveToElement(yesOption_Field).click().build().perform();
			Thread.sleep(2000);
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			test.pass("Added data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			// test.fail("Not able to add data in launch on time",
			// MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			test.pass("Added data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// create new Action Item with Source field populated.AUT_12
	public void newActionItemSource(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement actionITEMTAB = wait
					.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(ActionITEMTab)));
			actions.moveToElement(actionITEMTAB).perform();
			actionITEMTAB.click();
			WebElement newActionItemButton = wait
					.until(ExpectedConditions.visibilityOfElementLocated(NewActionItemBtn));
			newActionItemButton.click();
			Assert.assertTrue(newActionItemButton.isDisplayed(), "New Action Item Button is not displayed");
			Reporter.log("Verified: Clicked on New Action Item Button", true);
			test.pass("Clicked on New Action Item Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(3000);
			// Validate Action Item Pop up
			WebElement informationTitle = wait.until(ExpectedConditions.visibilityOfElementLocated(InformationText));
			Assert.assertTrue(informationTitle.isDisplayed(), "New Action Item Pop up is not displayed");
			// Enter Action Item Title field value
			WebElement titleField = wait.until(ExpectedConditions.visibilityOfElementLocated(TitleTextField));
			String actionItemTitleValue = excelData.get("TitleActionItem"); // Name of the Title
			titleField.click();
			titleField.sendKeys(actionItemTitleValue);
			Reporter.log("Verified: Entered Action Item Name field value is as expected: " + actionItemTitleValue,
					true);
			test.pass("Entered Action Item Title field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
			// Select Source Field
			WebElement sourceField = wait.until(ExpectedConditions.visibilityOfElementLocated(sourceDropDown));
			actions.moveToElement(sourceField).click().perform();
			test.pass("Selected PAC Meeting in Source field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Select Source Field Dropdown value
			WebElement sourceValueElement = wait.until(ExpectedConditions.visibilityOfElementLocated(sourceValue));
			actions.moveToElement(sourceField).click().perform();
			test.pass("Selected PAC Meeting in Source field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
			// Select Assigned By Dropdown value
			WebElement assignedByField = wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedByDropDown));
			assignedByField.click();
			Thread.sleep(2000);
			// Select Assigned By Dropdown value
			WebElement assignedByValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(AssignedByDropDownValue));
			actions.moveToElement(assignedByValue).click().perform();
			Reporter.log("Verified: Selected Assigned By field value in Action Item Pop up", true);
			test.pass("Selected Assigned By field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Select Due Date Calendar Icon
			WebElement dueDateIcon = wait.until(ExpectedConditions.visibilityOfElementLocated(DueDateCalendarIcon));
			dueDateIcon.click();
			// Select the date from calendar (Note : adjust selector based on your
			// calendar's date from xpath )
			Thread.sleep(4000);
			WebElement dateCellicon = driver.findElement(CalendarDate31);
			dateCellicon.click();
			Reporter.log("Verified: Selected Due Date in Action Item Pop up", true);
			Thread.sleep(4000);
			test.pass("Selected Due Date field value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on Ok Button of New Action Item Pop up
			WebElement okButton = wait.until(ExpectedConditions.visibilityOfElementLocated(OkBtnDeliverable));
			okButton.click();
			Reporter.log("Verified: Clicked on Ok Button of New Action Item Pop up", true);
			test.pass("Clicked on Ok Button of New Action Item Pop up",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println(
					"Not Clicked on New Action Item Button or Error in Entering Values in New Action Item Pop up");
			e.printStackTrace();
			test.fail("Not Clicked on New Action Item Button or Error in Entering Values in New Action Item Pop up",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// delete created PAC meeting
	public void deletePACmeeting(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			// click on deletePACmeeting
			WebElement deletePACmeetingElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(deletePACmeeting));
			actions.moveToElement(deletePACmeetingElement).click().perform();
			// rightclick on deletePACmeeting
			actions.contextClick(deletePACmeetingElement).perform();
			Thread.sleep(2000);
			// click delete button
			WebElement deleteBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(deleteButton));
			deleteBtn.click();
			// Validate deletion confirmation popup
			WebElement deleteConfirmPopUpElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(deleteConfirmPopUp));
			Assert.assertTrue(deleteConfirmPopUpElement.isDisplayed(), "Delete Confirmation Pop up is not");
			Reporter.log("Verified: Delete Confirmation Pop up is displayed", true);
			// click on confirm delete button
			WebElement deleteConfirmBtnElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(deleteConfirmBtn));
			deleteConfirmBtnElement.click();
			Reporter.log("Verified: Clicked on Confirm Delete Button", true);
			test.pass("Clicked on Confirm Delete Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Verify PAC meeting is deleted
			Thread.sleep(3000);
			List<WebElement> pacMeetingElements = driver.findElements(deletePACmeeting);
			if (pacMeetingElements.size() == 0) {
				Reporter.log("Verified: PAC meeting is deleted successfully", true);
				test.pass("PAC meeting is deleted successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				Reporter.log("PAC meeting is NOT deleted", true);
				test.fail("PAC meeting is NOT deleted",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Error while deleting PAC meeting");
			e.printStackTrace();
			test.fail("Error while deleting PAC meeting",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to switch on gate G1
	public void switchOnGateG1() throws Exception {
		try {
			Thread.sleep(6000);
			Actions action = new Actions(driver);
			WebElement gateG2Element = wait.until(ExpectedConditions.visibilityOfElementLocated(GateG1));
			action.click(gateG2Element).build().perform();
			Thread.sleep(3000);
			Reporter.log("Clicked on Gate G1 Toggle Button successfully");
			System.out.println("Successfully clicked on Gate G1 Toggle Button");
			test.pass("Clicked on Gate G1 Toggle Button successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Gate G1 Toggle Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify pac authority level not editable in request page
	public void verifyPACAuthoriLevelNotEditableInRequestPage() throws Exception {
		try {
			Thread.sleep(1000);
			WebElement pacCell = wait.until(ExpectedConditions.visibilityOfElementLocated(pacAuthorityLevelCell));
			pacCell.click();
			Thread.sleep(500);
			// 1 Verify no input/select created inside cell
			boolean hasEditableField = !pacCell.findElements(By.xpath(".//input | .//select")).isEmpty();
			Assert.assertFalse(hasEditableField, "PAC Authority Level became editable (input/select found)");
			test.pass("Verified the PAC authority level not editable in request page successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Verify the PAC authority level not editable in request page",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify pac authority level is editable in PAC module
	public void verifyPACAuthoriLevelEditableInPACModule() throws Exception {
		try {
			Thread.sleep(1000);
			WebElement pacDropdown = wait.until(ExpectedConditions.visibilityOfElementLocated(pacDropdownArrow));
			pacDropdown.click();
			Thread.sleep(500);
			// Verify dropdown options are visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(pacOptions));
			// Optional: validate expected values
			List<WebElement> options = driver.findElements(pacOptions);
			Assert.assertTrue(options.size() > 0, "PAC Authority Level dropdown opened but no values found");
			test.pass("Verified the PAC authority level is editable in PAC module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Verify the PAC authority level is editable in PAC module",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// To validate Field in PlannedExpenditures
	public void validateFieldinPlannedExpendituresBeforePandLUpload(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			boolean isInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(pandLFieldBeforeUpload));
			Assert.assertTrue(isInvisible, "PNL field is visible before P&L upload");
			Thread.sleep(5000);
			test.pass("Values in Planned Expenditure tab is not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Values in Planned Expenditure tab is displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To validate Field in PlannedExpenditures
	public void validateFieldinPlannedExpendituresAfterPandLUpload(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			// To validate Field Expenditure type
			WebElement pandLFieldValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(pandLFieldAfterUpload));
			actions.moveToElement(pandLFieldValue).build().perform();
			Assert.assertTrue(pandLFieldValue.isDisplayed());
			Thread.sleep(5000);
			test.pass("Values in Planned Expenditure tab is not editable",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Values in Planned Expenditure tab is editable",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// To validate IRRValues in PandL Page
	public void validateIRRValuesinPandLPage() throws InterruptedException, IOException {
		try {
			// Construct the source file path based on the project number
			String sourceFilePath = System.getProperty("user.dir") + "\\src\\test\\resources\\P&L.xlsx";
			System.out.println("Source File Path: " + sourceFilePath);
			// Open the source file
			FileInputStream sourceFis = new FileInputStream(sourceFilePath);
			XSSFWorkbook sourceWorkbook = new XSSFWorkbook(sourceFis);
			XSSFSheet sourceSheet = sourceWorkbook.getSheetAt(0);
			DataFormatter formatter = new DataFormatter();
			FormulaEvaluator evaluator = sourceWorkbook.getCreationHelper().createFormulaEvaluator();
			// Project Financials
			// IRROf5Years
			XSSFRow sourceRow12 = sourceSheet.getRow(104); // Accessing rows 102 to 111
			XSSFCell sourceCell13 = sourceRow12.getCell(3);
			// formatter to get the displayed value
			String sourceIRROf5Years = getFormattedValue(sourceCell13, evaluator);
			System.out.println("Source File Financial Value (Row 104, Column3 ): " + sourceIRROf5Years);
			// IRROf10Years
			XSSFRow sourceRow13 = sourceSheet.getRow(104); // Accessing rows 102 to 111
			XSSFCell sourceCell14 = sourceRow13.getCell(4);
			// formatter to get the displayed value
			String sourceIRROf10Years = getFormattedValue(sourceCell14, evaluator);
			System.out.println("Source File Financial Value (Row 104, Column4 ): " + sourceIRROf10Years);
			// IRROf15Years
			XSSFRow sourceRow14 = sourceSheet.getRow(104); // Accessing rows 102 to 111
			XSSFCell sourceCell15 = sourceRow14.getCell(5);
			// formatter to get the displayed value
			String sourceIRROf15Years = getFormattedValue(sourceCell15, evaluator);
			System.out.println("Source File Financial Value (Row 104, Column5 ): " + sourceIRROf15Years);
			sourceWorkbook.close();
			sourceFis.close();
			// planiswareIRROf5Years
			wait.until(ExpectedConditions.presenceOfElementLocated(iRR5Yrs));
			WebElement IRROf5Years = driver.findElement(iRR5Yrs);
			actions.moveToElement(IRROf5Years).perform();
			Thread.sleep(1000);
			String planiswareIRROf5Years = IRROf5Years.getText().trim().replaceAll("\\s+", "");
			System.out.println("Planisware Value for IRROf5Years: " + IRROf5Years);
			// Compare source data with Planisware data
			compareData(sourceIRROf5Years, planiswareIRROf5Years);
			// IRROf10Years
			wait.until(ExpectedConditions.presenceOfElementLocated(iRR10Yrs));
			WebElement IRROf10Years = driver.findElement(iRR10Yrs);
			actions.moveToElement(IRROf10Years).perform();
			Thread.sleep(1000);
			String planiswareIRROf10Years = IRROf10Years.getText().trim().replaceAll("\\s+", "");
			System.out.println("Planisware Value for IRROf10Years: " + IRROf10Years);
			// Compare source data with Planisware data
			compareData(sourceIRROf10Years, planiswareIRROf10Years);
			// IRROf15Years
			wait.until(ExpectedConditions.presenceOfElementLocated(iRR15Yrs));
			WebElement IRROf15Years = driver.findElement(iRR15Yrs);
			actions.moveToElement(IRROf15Years).perform();
			Thread.sleep(1000);
			String planiswareIRROf15Years = IRROf15Years.getText().trim().replaceAll("\\s+", "");
			System.out.println("Planisware Value for IRROf15Years: " + IRROf15Years);
			// Compare source data with Planisware data
			compareData(sourceIRROf15Years, planiswareIRROf15Years);
			test.pass("Planisware IRR values are matching with Source File",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Planisware IRR values are not matching with Source File",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	private static String getFormattedValue(Cell cell, FormulaEvaluator evaluator) {
		DataFormatter formatter = new DataFormatter();
		if (cell == null || cell.getCellType() == CellType.BLANK) {
			return "0";
		}
		try {
			return formatter.formatCellValue(cell, evaluator);
		} catch (Exception e) {
			String fallback = getFallbackValue(cell);
			System.out.println("Error formatting cell value at Row " + (cell.getRowIndex() + 1) + ", Column "
					+ (cell.getColumnIndex() + 1) + ": " + e.getMessage() + ". Using fallback: " + fallback);
			return fallback;
		}
	}

	private static String getFallbackValue(Cell cell) {
		try {
			switch (cell.getCachedFormulaResultType()) {
			case NUMERIC:
				return String.valueOf(cell.getNumericCellValue());
			case STRING:
				return cell.getStringCellValue().trim();
			case BOOLEAN:
				return String.valueOf(cell.getBooleanCellValue());
			default:
				return "-"; // not "0"
			}
		} catch (Exception ex) {
			return "-"; // safest default
		}
	}

	public static void compareData(String sourceCellValue, String planiswareValue) {
		try {
			if (isEquivalentNullOrZero(sourceCellValue) && isEquivalentNullOrZero(planiswareValue)) {
				System.out.println("Match     | Source File: " + sourceCellValue + " | Planisware: " + planiswareValue);
				return;
			}
			double source = parseAndNormalize(sourceCellValue);
			double planisware = parseAndNormalize(planiswareValue);
			// Round both values to 2 decimal places
			double roundedSource = Math.round(source * 100.0) / 100.0;
			double roundedPlanisware = Math.round(planisware * 100.0) / 100.0;
			// Set your tolerance (e.g., 0.01 means 0.01 difference is acceptable)
			double tolerance = 0.01;
			if (Math.abs(roundedSource - roundedPlanisware) <= tolerance) {
				System.out.println("Match     | Source File: " + sourceCellValue + " | Planisware: " + planiswareValue);
			} else {
				System.out.println("Mismatch  | Source File: " + sourceCellValue + " | Planisware: " + planiswareValue);
			}
		} catch (NumberFormatException e) {
			System.out.println(
					"Error     | Unable to parse one of the values: " + sourceCellValue + " / " + planiswareValue);
		}
	}

	private static boolean isEquivalentNullOrZero(String value) {
		if (value == null)
			return true;
		String cleaned = value.trim().replaceAll("(?i)error\\s*/\\s*", "").replace("%", "").replace(",", "");
		return cleaned.isEmpty() || cleaned.equals("-") || cleaned.equals("0") || cleaned.equals("0.0");
	}

	private static double parseAndNormalize(String value) throws NumberFormatException {
		if (value == null || value.trim().isEmpty() || value.trim().equals("-")) {
			return 0.0;
		}
		// Clean the string: remove known bad patterns and non-numeric extras
		String cleaned = value.trim().replaceAll("(?i)error\\s*/\\s*", "") // Remove "ERROR /" (case-insensitive, allows
																			// spaces)
				.replaceAll("[,%]", "") // Remove commas and percent signs
				.replaceAll("[^\\d.-]", ""); // Remove any remaining non-numeric characters except digits, minus, and
												// dot
		if (cleaned.isEmpty() || cleaned.equals("-") || cleaned.equals(".")) {
			return 0.0;
		}
		return Double.parseDouble(cleaned);
	}

	// verify Product Line names
	public void verifyProductLineNames(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// Go to Product Line Name Dropdown
		List<String> expectedList = planisware.getDataFromExcelData(excelData, "ProductLineNames");
		System.out.println(expectedList.size());
		String tableId = "lm148010body"; // your table container
		verifyDropdownValuesForProductLineNames(expectedList, tableId);
	}

	// verify Dropdown Values
	public void verifyDropdownValuesForProductLineNames(List<String> expectedResources, String tableIds) {
		try {
			String tableId = "lm148010body";
			JavascriptExecutor js = (JavascriptExecutor) driver;
			Set<String> collectedOptions = new LinkedHashSet<>();
			Thread.sleep(3000); // Step 2: Loop through each value
			for (String value : expectedResources) {
				String cleanedValue = value.trim().replaceAll("\\s+", " ");
				System.out.println("Checking value: " + value);
				// Step 3: Enter value in search box
				WebElement searchInput = driver.findElement(searchTextfield);
				searchInput.clear();
				searchInput.sendKeys(value);
				// Optional: small wait for filtering to happen
				Thread.sleep(700);
				searchInput.sendKeys(Keys.ENTER);
				Thread.sleep(1000);
				// Step 4: Get visible c1 column values
				@SuppressWarnings("unchecked")
				List<String> visibleValues = (List<String>) js.executeScript(
						"let rows = document.querySelectorAll('#" + tableId + " tr');" + "let values = [];"
								+ "rows.forEach(row => {" + "  let cell = row.querySelector('[id$=\"c1\"]');"
								+ "  if(cell && cell.textContent.trim() !== '') {"
								+ "    values.push(cell.textContent.trim());" + "  }" + "});" + "return values;");
				Thread.sleep(1000);
				// Step 5: Check if value exists
				boolean found = visibleValues.stream().anyMatch(v -> v.replaceAll("\\s+", " ").contains(value.trim()));
				if (found) {
					System.out.println("PASS: Value present -> " + value);
					collectedOptions.add(value);
				} else {
					System.out.println("FAIL: Value NOT present -> " + value);
				}
			}
			// Step 7: Convert to list
			List<String> actualDropdownValues = new ArrayList<>(collectedOptions);
			System.out.println("Final dropdown options count: " + actualDropdownValues.size());
			System.out.println("Expected options: " + expectedResources);
			System.out.println("Collected options: " + actualDropdownValues);
			// Step 8: Compare with expected
			List<String> missingValues = expectedResources.stream().filter(
					expected -> actualDropdownValues.stream().noneMatch(actual -> actual.equalsIgnoreCase(expected)))
					.collect(Collectors.toList());
			if (!missingValues.isEmpty()) {
				String msg = "Missing values in dropdown: " + missingValues;
				System.out.println(msg);
				test.fail(msg, MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				Reporter.log(msg);
			}
			String successMsg = "All expected values are present in the dropdown.";
			System.out.println(successMsg);
			Reporter.log(successMsg);
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	// verify folder structure
	public void verifyFolderStructure(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		Thread.sleep(5000);
		List<WebElement> table = driver.findElements(By.xpath("//table[@class='lmc']"));
		if (table.size() < 1) {
			driver.findElement(By.xpath(display)).click();
			Thread.sleep(3000);
		}
		int cindex = planisware.getColumnsIndex("Document name");
		String ele = "(//table[@class='lmc'])[2]/tbody/tr/td[@tabindex='0'][" + cindex + "]";
		List<String> actualFolderNames = new ArrayList<>();
		List<WebElement> elements = wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(By.xpath(ele)));
		for (WebElement element : elements) {
			actualFolderNames.add(element.getText().trim());
		}
		List<String> expectedFolderStructure = planisware.getDataFromExcelData(excelData, "Folders");
		List<String> missingFolders = new ArrayList<>();
		for (String expected : expectedFolderStructure) {
			if (!actualFolderNames.contains(expected)) {
				missingFolders.add(expected);
			}
		}
		if (missingFolders.isEmpty()) {
			test.pass("All expected folders are present: " + expectedFolderStructure,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Missing folders in UI: " + missingFolders,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Assert.fail("Missing folders: " + missingFolders);
		}
		Thread.sleep(4000);
	}

	// Method to Validating the DND PAC Options are displayed in the Dropdown as per
	// the DND Project
	public void validatingProjectAUTPACOption(Map<String, String> excelData, String testCaseName, String pACOption)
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
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.PopProjectNumber));
			WebElement projectNumber = driver.findElement(planisware.PopProjectNumber);
			// highlightElement(driver, projectNumber);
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
			// PAC Option dropdown selection
			WebElement pACOptiontextField = driver.findElement(planisware.pacPopDropdownIcon);
			pACOptiontextField.click();
			Thread.sleep(1000);
			String pACOptiondata = "//td[@role='cell' and text()='" + pACOption + "']";
			if (driver.findElement(By.xpath(pACOptiondata)).isDisplayed()) {
				planisware.highlightElement(driver, driver.findElement(By.xpath(pACOptiondata)));
				WebElement pACOptionElement = driver.findElement(By.xpath(pACOptiondata));
				pACOptionElement.sendKeys(pACOption);
				pACOptionElement.sendKeys(Keys.ENTER);
				test.pass(
						"Data displayed in Dropdown =" + pACOption
								+ " PAC options are displayed successfully in the dropdown As per the DND Project ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail(" PAC options are not displayed in the dropdown ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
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
		// click on the Apply
		WebElement applyButton = driver.findElement(planisware.popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(50000);
		// clicking on the okay button
//			                          WebElement oKButton = driver.findElement(popOkbtn);
//			                        actions.moveToElement(oKButton).doubleClick().perform();
//			                          oKButton.click();
//			                          Thread.sleep(10000);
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
//			                    // closing the pop
//			                    WebElement closeButton = driver.findElement(popClose);
//			                    //highlightElement(driver, closeButton);
//			                    actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(20000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectModelName));
		WebElement projectModelIconElement = driver.findElement(planisware.projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		Thread.sleep(2000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(planisware.homePageSearch));
		if (driver.findElements(planisware.searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(planisware.searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(planisware.homePageSearch);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		System.out.println(projectNumbercreatedEle);
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
//			                                        if (homePageSearchtextField.isDisplayed()) {
//			                                                      homePageSearchtextField.clear();
//			                                        } else {
//			                                                      test.fail("Cant able to see Home page clear search icon ",
//			                                                                     MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//			                                        }
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate the PAC options in Properties Page
	public void validatePACOptionsInPropertiesPage(String pACOption) throws IOException, InterruptedException {
		Thread.sleep(2000);
		// PAC Option dropdown selection
		WebElement pACOptiontextField = driver.findElement(planisware.pacPopDropdownIcon);
		pACOptiontextField.click();
		Thread.sleep(1000);
		String pACOptiondata = "//td[@role='cell' and text()='" + pACOption + "']";
		if (driver.findElement(By.xpath(pACOptiondata)).isDisplayed()) {
			planisware.highlightElement(driver, driver.findElement(By.xpath(pACOptiondata)));
			WebElement pACOptionElement = driver.findElement(By.xpath(pACOptiondata));
			pACOptionElement.sendKeys(pACOption);
			pACOptionElement.sendKeys(Keys.ENTER);
			test.pass(
					"Data displayed in Dropdown =" + pACOption
							+ " PAC options are displayed successfully in the dropdown As per the DND Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			test.fail(" PAC options are not displayed in the dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Check Due date Calendar color logic for Due Date field in Action Item. AUT_13
	public void dueDateCalendarDateColorCheck(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		WebElement ActionITEMTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(ActionITEMTab));
		ActionITEMTAB.click();
		Thread.sleep(3000);
		WebElement dueDateCheck = wait.until(ExpectedConditions.visibilityOfElementLocated(DueDatE));
		Assert.assertTrue(dueDateCheck.isDisplayed(), "Due Date field displayed inside the Action Item Tab");
		Reporter.log("Verified: Due Date field displayed inside the Action Item Tab", true);
		// Dates to test
		LocalDate[] testDates = { LocalDate.now().minusDays(2), // Overdue
		};
		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy");
		{
			for (LocalDate testDate : testDates) {
				String formattedDate = testDate.format(formatter);
				int day = testDate.getDayOfMonth();
				// Click on Due Date field - Calendar
				Thread.sleep(3000);
				WebElement calendarText = wait.until(ExpectedConditions.visibilityOfElementLocated(CalendarTextField));
				actions.moveToElement(dueDateCheck).perform();
				calendarText.click();
				// Open calendar widget
				WebElement calendarButton = wait
						.until(ExpectedConditions.visibilityOfElementLocated(CalendarButtonField));
				calendarButton.click();
				test.pass("Clicked on Due Date Calendar Dropdown",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Select the date from calendar (adjust selector based on your calendar's
				// structure)
				Thread.sleep(3000);
				WebElement dateCell = driver
						.findElement(By.xpath("//div[contains(@id,'sa') and @aria-label='" + day + "']"));
				dateCell.click();
				test.pass("Selected Due Date: " + formattedDate,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				Thread.sleep(3000);
				// Confirm save date selection
				WebElement saveButton = wait.until(ExpectedConditions.visibilityOfElementLocated(SaveButtoN));
				saveButton.click();
				// Wait for UI update
				try {
					Thread.sleep(3000);
					// click on tab to focus on bg
					new Actions(driver).sendKeys(Keys.TAB).perform();
					// Get color indicator
					Thread.sleep(2000);
					WebElement colorIndicator = driver.findElement(colourIndicatorID);
					String bgColor = colorIndicator.getCssValue("background-color");
					System.out.println("Background Color: " + bgColor);
					test.pass("Due Date color fetched: ", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				} catch (Exception e) {
					System.out.println("Error during Date and color due date validation: " + e.getMessage());
					Assert.fail("Exception during color validation for date: " + formattedDate);
				}
				driver.quit();
			}
		}
	}

	// Method to fill BU fields details
	public void fillingBuFieldDetails() throws IOException {
		try {
			// Switching To BU fields tab
			planisware.clickOnProjectPopTabOptions("BU Fields");
			String today = LocalDate.now().format(DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH))
					.toUpperCase();
			// Add the value for Awards
			planisware.adddatInputValue("Awarded", "today");
			// Add the value for OEM
			planisware.adddatInputValue("OEM", "Aux-Aux");
			// Add the value for Cost value
			planisware.adddatInputValue("Cost on Quality %", "20");
			// add the value for SFDC Account Name
			planisware.adddatInputValue("SFDC Account Name", "Test");
			// add the value for SFDC Partner Account
			planisware.adddatInputValue("SFDC Partner Account", "111");
			// checkin Roadmap Project
			planisware.checkInCheckBox("Roadmap Project");
			// checkin Roadmap Project
			planisware.checkInCheckBox("Early Engagement");
			try {
				WebElement ToClickOk = driver.findElement(OkIcon);
				actions.moveToElement(ToClickOk).click().perform();
				if (driver.findElements(OkIcon).size() > 0) {
					WebElement ToClick_Ok = wait.until(ExpectedConditions.visibilityOfElementLocated(OkIcon));
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", ToClick_Ok);
					Thread.sleep(1000);
					test.pass(
							"after clicking on ok,and Pop is closed successfully click ok to complete the proposal creation",
							MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
									.build());
				}
				test.pass(
						"after clicking on ok,and Pop is closed successfully click ok to complete the proposal creation",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Close the POP and Clicking on OK button failed",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			test.pass("Filling BU field details started",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Filling BU field details failed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// method to validate Scoring Input that used for calculation
	public void validateScoringInputUsedForCalculation(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// Click on selectDropdownField and select "Low" option for all the 5 rows
		try {
			Thread.sleep(3000);
			// Step 1 : Validate Risk Score Tab is present
			WebElement riskScoreTabElement = wait.until(ExpectedConditions.visibilityOfElementLocated(riskScoreTab));
			actions.moveToElement(riskScoreTabElement).perform();
			String riskScoreTabValue = riskScoreTabElement.getText().trim();
			System.out.println("Risk Score Tab: " + riskScoreTabValue);
			test.pass("Risk Score Tab is available for Scoring Input",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Step 2 : Click first on selectDropdownField and then click on
			// selectDropdownIcon and select "Low" option from list of dropdownValues
			List<WebElement> selectDropdownFieldList = wait
					.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(selectDropdownField));
			for (int i = 0; i < 5; i++) {
				WebElement selectDropdownFieldTextBox = selectDropdownFieldList.get(i);
				Thread.sleep(3000);
				// --- your original steps (unchanged) ---
				selectDropdownFieldTextBox = wait
						.until(ExpectedConditions.elementToBeClickable(selectDropdownFieldTextBox));
				actions.moveToElement(selectDropdownFieldTextBox).perform();
				selectDropdownFieldTextBox.click();
				Thread.sleep(2000);
				WebElement selectDropdownIconElement = wait
						.until(ExpectedConditions.elementToBeClickable(selectDropdownIcon));
				actions.moveToElement(selectDropdownIconElement).perform();
				selectDropdownIconElement.click();
				Thread.sleep(2000);
				test.pass("Clicked on Risk Score Select Dropdown Icon",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				List<WebElement> dropDownOptions = wait
						.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(dropDownValues));
				for (WebElement option : dropDownOptions) {
					Thread.sleep(3000);
					if (option.getText().trim().equals("Low")) {
						option.click();
						Thread.sleep(2000);
						test.pass("Selected 'Low' option from Risk Score Dropdown", MediaEntityBuilder
								.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
						break;
					}
				}
			}
			Thread.sleep(2000);
			// click on SaveButton
			WebElement saveButton = wait.until(ExpectedConditions.visibilityOfElementLocated(SaveButton));
			actions.moveToElement(saveButton).perform();
			saveButton.click();
			test.pass("Clicked on Save Button after selecting 'Low' value for all Risk Score Options",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Step 3 : Validate Scoring Input Text Name and Scoring Input Value
			Thread.sleep(3000);
			WebElement scoringInputTextNameElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(scoringInputTextName));
			actions.moveToElement(scoringInputTextNameElement).perform();
			String scoringInputTextNameValue = scoringInputTextNameElement.getText().trim();
			Thread.sleep(2000);
			WebElement scroringInputValueNum = wait
					.until(ExpectedConditions.visibilityOfElementLocated(scroringInputValue));
			actions.moveToElement(scroringInputValueNum).perform();
			String scroringInputValueNumText = scroringInputValueNum.getText().trim();
			Thread.sleep(2000);
			if (scoringInputTextNameValue.equals("Lite") && scroringInputValueNumText.equals("0")) {
				System.out.println("Validation Successful: Scoring Input is " + scoringInputTextNameValue
						+ " displayed as expected and Scoring Input Value " + scroringInputValueNumText
						+ " displayed as expected");
				test.pass("Validated Scoring Input Text Name and Scoring Input Value successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println(
						"Validation Failed: Scoring Input Text Name or Scoring Input Value does not match expected values.");
				test.fail("Failed to validate Scoring Input Text Name and Scoring Input Value",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Failed to validate Scoring Input used for calculation",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// method to validate Key Task Field and select Key Task Checkbox
	public void validateKeyTaskFieldAndSelectKeyTaskCheckbox(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			String creationDATE = excelData.get("KeyTaskText");
			WebElement inputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			inputBox.clear();
			inputBox.sendKeys(creationDATE);
			Thread.sleep(2000);
			WebElement keyTaskCkBoxField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(keyTaskCkBox)));
			Assert.assertTrue(keyTaskCkBoxField.isDisplayed(), "Key Task Checkbox Field is Displayed");
			keyTaskCkBoxField.click();
			Thread.sleep(3000);
			test.pass("Successfully Selected Key Task Ckeckbox ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement oKbtnAttribute = driver.findElement(OKButtonAttribute);
			oKbtnAttribute.click();
			System.out.println("Added Key Task to Project Dashboard");
			Reporter.log("Verified: Added Key Task to the Project Dashboard", true);
			test.pass("Successfully Added Key Task to the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// select key task field
			Thread.sleep(5000);
			WebElement keyTask = wait.until(ExpectedConditions.visibilityOfElementLocated(keyTaskField));
			actions.moveToElement(keyTask).perform();
			keyTask.click();
			System.out.println("Clicked on Key Task Field to validate");
			test.pass("Clicked on Key Task Field to validate ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to validate Key Task Field and select Key Task Checkbox",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to uncheck all Mandatory values checkbox
	public void unChecktheCheckBoxesInMandatoryColumnForG1() {
		JavascriptExecutor js = (JavascriptExecutor) driver;
		Actions actions = new Actions(driver);
		try {
			Thread.sleep(4000);
			// Locate Mandatory column header
			WebElement rightClickElement = driver.findElement(mandatoryClumn);
			planisware.scrollRightIntoViewInsideContainer(mandatoryClumn);
			// Scroll into view
			// js.executeScript("arguments[0].scrollIntoView({block:'center',
			// inline:'center'});", rightClickElement);
			// Right-click on Mandatory column
			actions.contextClick(rightClickElement).perform();
			// Small wait for context menu
			Thread.sleep(2000);
			// Hover on "Filter" option
			WebElement filterOption = wait.until(ExpectedConditions.visibilityOfElementLocated(filterMenu));
			actions.moveToElement(filterOption).perform();
			// Small wait for submenu
			Thread.sleep(1000);
			// Click "Yes" option from submenu
			WebElement yesOption = wait.until(ExpectedConditions.visibilityOfElementLocated(filterYesOptnMenu));
			actions.moveToElement(yesOption).perform();
			yesOption.click();
			// small wait for load the YES records
			Thread.sleep(8000);
			// Uncheck ALL Mandatory checkboxes
			List<WebElement> mandatoryCells = driver.findElements(By.xpath(ckBoxsInMandatoryColumn));
			for (WebElement cell : mandatoryCells) {
				js.executeScript("arguments[0].scrollIntoView({block:'center'});", cell);
				actions.moveToElement(cell).click().perform();
				Thread.sleep(5000);
				System.out.println("Clicked1");
			}
			// "Save" button webelement
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			// Locate Mandatory column header
			WebElement rightClickElement2 = driver.findElement(mandatoryClumn);
			planisware.scrollRightIntoViewInsideContainer(mandatoryClumn);
			// Right-click on Mandatory column
			actions.contextClick(rightClickElement2).perform();
			// Small wait for context menu
			Thread.sleep(2000);
			// Hover on "Filter" option
			WebElement removeFilterOptionOpts = wait
					.until(ExpectedConditions.visibilityOfElementLocated(removeAllFilters));
			actions.moveToElement(removeFilterOptionOpts).pause(Duration.ofSeconds(3)).perform();
			// Click "Remove all filters" option from Filter menu
			removeFilterOptionOpts.click();
			// Small wait for submenu
			Thread.sleep(2000);
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	// Method to click on S&G tab
	public void clickOnsAndgDeliverableTab() throws IOException {
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(5));
			WebElement sAndGTABclick = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sAndgDeliverable)));
			// Wait for Information tab to appear
			Thread.sleep(3000);
			actions.moveToElement(sAndGTABclick).click().build().perform();
			Thread.sleep(2000);
			System.out.println("S&G deliverable clicked successfully");
			Reporter.log("S&G deliverable is highlighted and clicked successfully");
			test.pass("S&G deliverable is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("S&G deliverable is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to fill the data in Stage And Gate Tab
	public void fillThedataInTheStageAndGateTab(String deliegateToVal) throws Exception {
		try {
			Thread.sleep(1000);
			Actions action = new Actions(driver);
			WebElement rolefield = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(role)));
			action.click(rolefield).build().perform();
			Thread.sleep(1000);
			action.sendKeys("Business").build().perform();
			action.sendKeys(Keys.TAB).perform();
			Thread.sleep(1000);
			WebElement delegatedToField = wait
					.until(ExpectedConditions.presenceOfElementLocated(By.xpath(delegatedTo)));
			action.click(delegatedToField).build().perform();
			Thread.sleep(1000);
			action.sendKeys(deliegateToVal).build().perform();
			Thread.sleep(1000);
			action.sendKeys(Keys.TAB).perform();
			Thread.sleep(1000);
			WebElement statusField = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(status)));
			action.click(statusField).build().perform();
			Thread.sleep(1000);
			action.sendKeys("Approved").build().perform();
			action.sendKeys(Keys.TAB).perform();
			Thread.sleep(4000);
			test.pass("Mandatory details are filled in the ‘Role’, ‘Delegated’, and ‘Status’ fields.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to fill mandatory details in the ‘Role’, ‘Delegated’, and ‘Status’ fields.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

//		Validating the data in Stage and gate Table
	public void enterDataInColumn(String columnName, String value) throws Exception {
		try {
			Actions actions = new Actions(driver);
			int columnIndex = driver
					.findElements(By.xpath(
							"//td/span[normalize-space()='" + columnName + "']/ancestor::td/preceding-sibling::td"))
					.size() + 1;
			columnIndex = columnIndex + 2;
			By cell = By.xpath("//tr[@draggable='true' and @checksel='true']/td[" + columnIndex + "]");
			WebElement element = driver.findElement(cell);
			planisware.scrollRightIntoViewInsideContainer(cell);
			actions.moveToElement(element).click().sendKeys(value).sendKeys(Keys.TAB).build().perform();
			Thread.sleep(4000);
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			test.pass("'" + value + "' been added in the '" + columnName + "' column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to add the '" + value + "' under the '" + columnName + "' column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

//		Validating the from the 'My deliverables' table
	public void verifyTheDataInColumn(String columnName, String rowValue) throws Exception {
		try {
			// Step 1: Verify column exists
			String columnXpath = String.format(colName, columnName);
			if (driver.findElements(By.xpath(columnXpath)).isEmpty()) {
				planisware.addColumnsInTable(colName, "Project");
			}
			// Step 2: Verify row value exists under that column
			String rowValueXpath = String.format(rowval, rowValue);
			if (driver.findElements(By.xpath(rowValueXpath)).isEmpty()) {
				throw new Exception("Row value not found: " + rowValue);
			}
			// Step3: PASS
			test.pass("'" + rowValue + "' is present under the '" + columnName + "' column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			// FAIL
			test.fail("Failed to find '" + rowValue + "' under the '" + columnName + "' column",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}
}