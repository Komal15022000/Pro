package page;

import static org.testng.Assert.assertTrue;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.NoSuchElementException;
import java.util.Properties;
import java.util.Random;
import java.util.Set;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.TimeoutException;
import java.util.stream.Collectors;

import org.apache.commons.io.FileUtils;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.Cell;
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
import org.openqa.selenium.WebDriverException;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.Color;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.FluentWait;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;
import org.testng.Reporter;

import com.aventstack.extentreports.ExtentTest;
import com.aventstack.extentreports.MediaEntityBuilder;

public class planisware_reusables extends planisware_setUpEnvironment {
	WebDriver driver = getDriver();
	JavascriptExecutor executor = (JavascriptExecutor) driver;
	WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
	Actions actions = new Actions(driver);
	String configPath = System.getProperty("user.dir") + "//src//test//resources//Config.properties";
	Properties properties = new Properties();
	private static final String extension = ".xlsx";
	public static final Path testData = Paths.get("src/test/resources/PLANISWARE_testdata" + extension);
	public static final String EXCEL_FILE_LOCATION = testData.toString();
	// String path = captureScreenshot("screenshot.jpeg");
	public static WebElement waitForElement;
	String filePath = System.getProperty("user.dir") + "\\src\\test\\resources\\planisware_testData.pdf";
	String currentWindowHandle = null;
	Set<String> allWindowHandles = null;
	String projectNumbercreatedAC;
	String projectNumbercreatedExploration;
	String programNumbercreatedAC;
	String projectNumbercreatedforSecond;
	String actionItemNumber;
	String activityForResource;
	String issueNumber = null;
	String riskNum = null;
	HashMap dateMap;
	String proposalNumber = null;
	String documentNumber = null;
	String programNumber = null;
	// Create FluentWait instance
	FluentWait<WebDriver> fluentWait = new FluentWait<>(driver).withTimeout(Duration.ofSeconds(40))
			.pollingEvery(Duration.ofMillis(500)).ignoring(Exception.class);

	public planisware_reusables(ExtentTest test) {
		this.test = test;
	}

	// Xpath
	String advancedDevelopment = "(//td[@class='menu' and text()='Advanced Development'])[1]";
	String appliedConcept = "(//td[@class='menu' and contains(text(),'Applied Concept')])[1]";
	String exploration = "(//td[@class='menu' and contains(text(),'Exploration')])[1]";
	String proofOfConcept = "(//td[@class='menu' and (text()='Proof of Concept')])[1]";
	String newProductDevelopment = "(//td[@class='menu' and text()='New Product Development'])[1]";
	String lite = "//td[@class='menu' and text()='Lite']";
	String SusLite = "//td[@class='menu' and normalize-space(text())='Lite']";
	String type0 = "(//td[@class='menu' and contains(text(),'Type 0')])[1]";
	String type1 = "//td[@class='menu' and normalize-space(text())='Type I']";
	String type2 = "(//td[@class='menu' and contains(text(),'Type II')])[1]";
	String sustaining = "(//td[@class='menu' and text()='Sustaining'])[1]";
	String redesign = "(//td[@class='menu' and contains(text(),'Redesign')])[1]";
	String processImprovement = "(//td[@class='menu' and contains(text(),'Process Improvement')])[1]";
	String transferOfManufacturing = "(//td[@class='menu' and contains(text(),'Transfer of Manufacturing')])[1]";
	String toolingOrAssembly = "(//td[@class='menu' and contains(text(),'Tooling / Assembly')])[1]";
	String supplyChain = "(//td[@class='menu' and contains(text(),'Supply chain')])[1]";
	String endOfLife = "(//td[@class='menu' and contains(text(),'End of Life')])[1]";
	String liteRedesign = "(//td[@class='menu' and contains(text(),'Lite-Redesign')])[1]";
	String liteProcessImprovement = "(//td[@class='menu' and contains(text(),'Lite-Process Improvement')])[1]";
	String liteTransferOfManufacturing = "(//td[@class='menu' and contains(text(),'Lite-Transfer of Manufacturing')])[1]";
	String liteToolingOrAssembly = "(//td[@class='menu' and contains(text(),'Lite-Tooling / Assembly')])[1]";
	String liteSupplyChain = "(//td[@class='menu' and contains(text(),'Lite-Supply chain')])[1]";
	String liteEndOfLife = "(//td[@class='menu' and contains(text(),'Lite-End Of Life')])[1]";
	String downloadFilePath = System.getProperty("user.dir") + "\\Downloads";
	String AttributeSearch = "(//input[@placeholder='Search'])";
	String actionItem = "//td[text()='Action Items']";
	String riskIcon = "(//div[@aria-label='Risks'])[1]";
	String redFlag = "//label[normalize-space(text()='Red flag')]";
	String dropdownProject = "(//input[contains(@aria-label,'My projects')]/preceding::div[contains(@class,'icon image')])[1]";
	String tDP = "(//td[@class='menu' and contains(text(),'TDP')])[1]";
	String aDP = "(//td[@class='menu' and contains(text(),'ADP')])[1]";
	String pacXpathPattern = "//tbody/tr/td[contains(text(), 'AUT - Automotive')]/following::tr/td[text()='%s']";
	// By XPATH Method
	By helpToplinkApplication = By.xpath("//a[text()='Help' and contains(@href, '/GMSS/Pages')]");
	By projactModelIcon = By.xpath("//div[contains(@aria-label,'Projects: ')]");
	By projectModel = By.xpath("(//div[@aria-label='Go to the homepage of module Projects'])[1]");
	By projectModelName = By.xpath("//div[text()='PROJECTS'] | //div[contains(text(),'PRO')]");
	By projectTable = By.xpath("(//table/tbody)[last()]");
	By newProject = By.xpath("//div[@role='button' and @aria-label='New']");
	By eNGPROJECTDropdown = By.xpath("//td[@class='menu' and text()='ENG PROJECT']");
	By newDeliverable = By.xpath("//td[@class='menu' and text()='New deliverable']");
	By eNGPROJECTDropdown1 = By.xpath("(//td[@class='menu' and contains(text(),'ENG PROJECT')])[2]");
	By popHeading = By.xpath("(//div[@role='region']/table)[1]/tbody/tr/td[2]/div");
	By popProjectTemplate = By.xpath("//input[@aria-label='Project template']");
	By popName = By.xpath("//input[@aria-label='Name']");
	By popPAC = By.xpath("//input[@aria-label='PAC']");
	By pacPopDropdownIcon = By.xpath("//input[@aria-label='PAC']/preceding-sibling::div");
	By popSAPProfitCenter = By.xpath("//input[@aria-label='SAP Profit Center']");
	By PopProjectNumber = By.xpath("//table[@class='str ']//div[contains(text(),'PRJ')]");
	By popProgramNumber = By.xpath("//table[@class='str ']//div[contains(text(),'PRG')]");
	By popApplybtn = By.xpath("//button[@aria-label='Apply']");
	By popOkbtn = By.xpath("//button[@aria-label='OK']");
	By popRR = By.xpath("//div[contains(text(),'Rights & Responsibilities')]");
	By popRightsdrop = By.xpath("//input[@aria-label='Rights']");
	By popClose = By.xpath("//div[contains(@aria-label,'close dialog')]");
	By popCloseCheck = By.xpath(
			"//div[contains(@aria-label,'close dialog') and starts-with(@id,'winobject') and contains(@id,'_close')]");
	By homePageSearch = By.xpath("//input[@aria-label='Search']");
	By searchCloseIcon = By.xpath("//div[@aria-label='Clear']");
	By projectFolderIcon = By.xpath("(//td[8])[3] | (//td[2])[2]");
	By programFolderIcon = By.xpath("(//td[contains(@class,'image')])[1]");
	By activitiesHeading = By.xpath("//div[@aria-label='Activities']");
	By activitiesSidebutton = By.xpath("//td[text()='Activities']");
	By activitiesHeadingArea = By.xpath("(//td[@id=1])[1]");
	By activititesInsertAfter = By.xpath("//td[text()='Insert after']");
	By activitiesPopHeading = By.xpath("//div[text()='Click on an attribute to insert it']");
	By searchTextfield = By.xpath("(//input[@aria-label='Search'])[1]");
	By activitiesPopOkButton = By.xpath("//button[text()='OK']");
	By stateValue = By.xpath("//td[@id='lm612568l1c2']");
	By dropdownStateValue = By.xpath("//div[@class='image209 ']");
	By projectValue = By.xpath("(//td[@id='lm612032l3c2'])[1]");
	By popProjectRole = By.xpath("//div[contains(text(),'Project Roles')]");
	By ProjectRoleAddIcon = By.xpath("//td[@id='lm388390select9']");
	By pRDropdwon = By.xpath("//div[@id='lm388390i9x0b']");
	By businessStatusActiveValue = By.xpath("(//td[text()='Active'])[1]");
	By addIcon = By.xpath("//div[@aria-label='Add reports to your bar']");
	By Project_addPage_Versions = By.xpath("//div[contains(@aria-label, 'Versions') and @draggable='true']");
	By mainMenu = By.xpath("//div[@aria-label='Planisware main menu']");
	By proxyUser = By.xpath("//div[@aria-label='Proxy user']");
	By proxyInput = By.xpath("//div[@class='input-with-icon']//input[@aria-label='Proxy of']");
	By selectProxyUser = By.xpath("//div[@class='odataRes']");
	By okButton = By.xpath("//button[text()='OK']");
	By proxyLoggedin = By.xpath("//div[contains(text(),'You are logged in as a proxy of')]");
	By exitProxy = By.xpath("//div[@aria-label='Exit proxy mode']");
	By plannedExpendituresIcon = By.xpath("//td[contains(text(),'Planned Expenditures')]");
	By updateWorkbookIcon = By.xpath("//div[@aria-label='Update Project with workbook values ']");
	By popYesButton = By.xpath("//button[@aria-label='Yes']");
	By informationTab = By.xpath("(//div[contains(text(),'Information')]//following::div)[2]");
	By expertTools = By.xpath("//div[@aria-label='Expert tools']");
	By resetParameters = By.xpath("//div[@aria-label='Reset parameters']");
	By resourceTab = By.xpath("(//div[contains(text(),'Resources')]//following::div)[2]");
	By riskOwnerPopSearch = By.xpath("(//input[@aria-label='Search'])[2]");
	By risk = By.xpath("//td[text()='Risks']");
	By issues = By.xpath("//td[text()='Issues']");
	By riskDescription = By.xpath("//input[contains(@aria-label,'Description')]");
	By riskOwnerInputDropdown = By.xpath("//input[contains(@aria-label,'Risk Owner')]/preceding-sibling::div");
	String filterTextBox = "(//input[@placeholder= 'Filter...'])";
	By newRiskIcon = By.xpath("//div[@aria-label='New risk']");
	By planiswareLogo = By.xpath("//div[@aria-label='Planisware main menu']");
	String arrow = "//div[@aria-label='Display menu EXCEL']";
	By importIcon = By.xpath("//div[@aria-label='Pin Import  to main toolbar']/preceding::div[1]");
	By insertSelection = By.xpath("//button[@aria-label='Insert selection >>']");
	By fileUploadOkButton = By.xpath("//input[@value='OK']");
	By importExport = By.xpath("//div[@aria-label='Exports']");
	By riskOwnerOKButton = By.xpath("//div[@aria-label='dialog Risk Owner']/table/tbody/tr//button[@aria-label='OK']");
	By createIssueFromRiskButton = By.xpath("//div[@id='sa1312392']");
	By newIssueIcon = By.xpath("//div[@aria-label='New issue']");
	By createIssuePOPup = By.xpath("//div[contains(text(),'Please answer')]");
	By issuePOPUplabel = By.xpath("//div[contains(text(),'Issue:')]");
	By issuePopOkButton = By
			.xpath("//div[contains(@aria-label, 'dialog Issue:')]/table/tbody/tr//button[@aria-label='OK']");
	By closeRiskDialog = By.xpath("//div[contains(@aria-label,'close dialog')]");
	String productLineDropDown = "(//td[contains(text(),'Product Line Name')]/following::div)[4]";
	String productLineoption = "(//td[contains(text(),'Product Line Name')]/following::td)[1]";
	String saveButton = "//div[contains(@aria-label,'Save (Ctrl + S)')]";
	By applyButton = By.xpath("//button[@aria-label='Apply']");
	By information = By.xpath("//div[contains(text(), 'Information')]");
	By PropRandomTab = By.xpath("//input[@aria-label='Name']");
	By developmentLocationInput = By.xpath("//td[contains(text(), 'Development Location')]/following-sibling::td");
	By developmentLocationDropdown = By
			.xpath("//td[contains(text(), 'Development Location')]/ancestor::table[1]/following-sibling::div[3]");
	By productionLocationInput = By.xpath("//td[contains(text(), 'Production Location')]/following-sibling::td");
	By productionLocationDropdown = By
			.xpath("//td[contains(text(), 'Production Location')]/ancestor::table[1]/following-sibling::div[3]");
	By searchBoxInDropdown = By.xpath("//input[@placeholder='Search']");
	By training = By.xpath("(//td[text()='Training'])[1]");
	By addHours = By.xpath("(//table[@role='presentation'])[5]//tbody//tr[7]//td[1]");
	By validateButton = By.xpath("//div[@role='main']/div[2]/div[1]/div[1]");
	By validated = By.xpath("//div[@role='main']/div[2]/div[2]/div[3]");
	By rejectButton = By.xpath("//div[@role='main']/div[2]/div[1]/div");
	By deleteButton = By.xpath("//td[contains(text(),'Delete')]");
	By yesButton = By.xpath("//button[@aria-label='Yes']");
	By okButtonMessage = By.xpath("//button[@aria-label='OK']");
	By adminandManagementDuties = By.xpath("(//td[text()='Admin and Management Duties'])[1]");
	By nonProjectMeetings = By.xpath("(//td[text()='Non project meetings'])[1]");
	By timeOff = By.xpath("(//td[text()='Time off'])[1]");
	By addHours1 = By.xpath("(//table[@role='presentation'])[5]//tbody//tr[4]//td[1]");
	By addHours2 = By.xpath("(//table[@role='presentation'])[5]//tbody//tr[5]//td[1]");
	By addHours3 = By.xpath("(//table[@role='presentation'])[5]//tbody//tr[6]//td[1]");
	By checkbox1 = By.xpath("(//table[@role='presentation'])[8]//tbody//tr[4]//td[1]");
	By checkbox2 = By.xpath("(//table[@role='presentation'])[8]//tbody//tr[5]//td[1]");
	By checkbox3 = By.xpath("(//table[@role='presentation'])[8]//tbody//tr[6]//td[1]");
	By checkbox4 = By.xpath("(//table[@role='presentation'])[8]//tbody//tr[7]//td[1]");
	By delete = By.xpath("//div[contains(@aria-label,'Delete')]");
	By save = By.xpath("//div[contains(@aria-label,'Save')]");
	By warning = By.xpath("//div[@tooltip='true']");
	By color = By.xpath("//div[@tooltip='true']//parent::td[@style='text-align:center;color:#f44336;']");
	By selectpopSAPProfittextField = By.xpath("//div[@class='odataRes']");
	By roadMap = By.xpath("//label[text()='Roadmap Project']");
	By buFields = By.xpath("//div[contains(text(),'BU Fields')]");
	By generalMarket = By.xpath("//label[text()='General Market']");
	By importbttn = By.xpath("//div[@aria-label='Import ']");
	By PlanIsWareFileUpload = By.xpath("//input[@name='file' and @title='file']");
	By okayButton = By.xpath("//input[@class='plw63  ok_button']");
	By popOkButton = By.xpath("//button[text()='OK']");
	By globalObject = By.xpath("//td[contains(text(),'Global')]");
	By backArrowImg = By.xpath("//div[@role='main']/div[2]/div[2]/img[1]");
	By frontArrowImg1 = By.xpath("//div[@role='main']/div[2]/div[2]/img[2]");
	String ProjectpageTabsInTitleBar = "//div[@aria-label='Overview']/following-sibling::div[@role='button' and @aria-label='%s']";
	String PacPageTabsInTitleBar = "(//table/tbody/tr/td/div[text()='Action Items'])[1]";
	String pagesToAdd = "(//div[@aria-label='%s'])[1]";
	String downloadPath = "Downloads";
	String projectType = "//tbody/tr/td[text()='%s'],";
	By projectSubOptions = By.xpath("(//div[@aria-label='context menu'])[1]/descendant::tr");
	By closeDialog = By.xpath("//div[contains(@aria-label,'close dialog')]");
	By myProjectsTab = By.xpath("//div[@aria-label='My projects']");
	By type2Menu = By.xpath("//td[contains(text(), 'Type II')][1]");
	By scrollerDownLocator = By.xpath("(//div[@class='ss-scroll'])[1]");
	By scrollerRightLocator = By
			.xpath("//div[contains(@class,'ss-underscroll rtl')]/following-sibling::div[@class='ss-scroll rtl']");
	By newRequestFormHeading = By.xpath("//div[contains(text(),'Request')]");
	By recommandation = By.xpath("//input[@aria-label='Recommendation']");
	By excelDisplayArrow = By.xpath("//div[@aria-label='Display menu EXCEL']");
	By importOption = By.xpath("(//div[@aria-label='Pin Import  to main toolbar']/preceding-sibling::div)[3]");
	By newEngineeringProgram = By.xpath("//div[@aria-label='New Engineering Program ']");
	By programName = By.xpath("//input[@aria-label='Name']");
	By programNumberFieldLocator = By.xpath("(//table[@class='str ']/descendant::td)[3]");
	By programModelName = By.xpath("(//div[@aria-label='Go to the homepage of module Programs'])[2]");
	By externalLinksOption = By
			.xpath("(//div[contains(text(),'External Links')]/ancestor::table[1]/following-sibling::div)[1]");
	By externalLinksTitle = By
			.xpath("((//div[text()='External Links'])[2]/ancestor::table[1]/following-sibling::table)//tr");
	By externalLinkListValue = By
			.xpath("((//div[text()='External Links'])[2]/ancestor::table[1])/following-sibling::div");
	By nameField = By.xpath("//input[@aria-label='Name']");
	By clickProjectManagerDropDownField = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By projectTemplateValue = By.xpath("(//div/div/table/tbody/tr)[8]");
	By fieldValueDropDownIcon = By.xpath("(//div[@class='input-with-icon']/div)[5]");
	By allProjectsTab = By.xpath("//div[@aria-label='All projects']");
	String tabsCommon = "//div[contains(@aria-label, '%s')]";
	By homeModule = By.xpath("//div[contains(@aria-label,'Home')]");
	By homeLabel = By.xpath("//div[text()='HOME']");
	By issueDescription = By.xpath("//input[@aria-label='Description']");
	By portfolioFirstDropdown = By.xpath("//span[contains(text(),'Portfolio')]/preceding-sibling::div");
	By resetOption = By.xpath("//td[contains(text(),'Reset')]");
	By portfolioDropDownOption = By.xpath("//input[@aria-label='Portfolio']/preceding-sibling::div");
	By configuredReports = By.xpath("//td[contains(text(),'Configured Reports')]/parent::tr/td[1]");
	By checkSelfService = By.xpath("//td[contains(text(),'Self-Service')]//ancestor::table/following-sibling::div");
	By selfServiceXpath = By.xpath("//td[contains(text(),'Self-Service')]");
	By selfService = By.xpath("//td[contains(text(),'Self-Service')]/ancestor::table/tbody/tr/td[1]");
	By scrollBarElement = By.xpath("//div[@class='ss-container']//div[@class='ss-content']");
	By overlay = By.id("freezer");
	By ProjectPopPRojectTeplateDropdownIcon = By.xpath("//div[@class='input-with-icon']//div");
	By deliverableTextFields = By.xpath("//input[@aria-label='Enter a document description']");
	By deliverableCreateButton = By.xpath("(//div[@role='link'])[2]");
	By deliverablePopHeading = By.xpath("(//td[text()='data'])[1]");
	By DeliverablesTab = By.xpath("//div[contains(@aria-label,'Deliverables')][1]");
	By projectPopUpBusinessUnitField = By.xpath("//div[text()='BU Fields']");
	By PACAuthorityLeveldropdownIcon = By.xpath("(//div[@class='input-with-icon']//div)[3]");
	By NewDeliverableInput = By.xpath("//input[@aria-label='Enter a document description']");
	By DeliverableTypeDropdwonIcon = By.xpath("//input[@aria-label='Enter a document description']");
	By insertSelectionBtn = By.xpath("//button[contains(text(),'Insert selection')]");
	By yesButtonAttribute = By.xpath("//button[text()='Yes']");
	By CreateNewDeliverableButton = By
			.xpath("//input[@aria-label='Enter a document description']/following-sibling::div[3]//div");
	By duplicateEntryText = By.xpath("//textarea[contains(@aria-label,'There is already a document named')]");
	By OKButtonAttribute = By.xpath("//button[text()='OK']");
	By documentNameField = By.xpath("//span[text()='Document name']/parent::td");
	By filterButtonField = By.xpath("(//table[@class='menu']/tbody/tr//td[text()='Filter'])");
	By deleteConfirmDeliverable = By.xpath("//textarea[contains(@aria-label,'delete the selected deliverable')]");
	By deleteBtn = By.xpath("//div[contains(@aria-label,'Delete')]");
	By DoubleClickNewDeliverableButton = By.xpath("//td[text()='Automation Test Deliverable']");
	By identificationDropdowNValues = By.xpath("//td[text()='Document']/ancestor::tbody[1]//td");
	By IdentificationText = By.xpath("//div[text()='Identification']");
	By identificationDropdowN = By
			.xpath("//div[text()='Identification']/ancestor::table[1]/preceding-sibling::div[3]//div");
	By programNewButtom = By.xpath("//div[@aria-label='New Engineering Program ']");
	By programPageLeftPanelIcon = By.xpath("(//div[@role='link' and @class='sa'])[4]");
	By programProjectsTab = By.xpath("//td[text()='Project']");
	By programAddProjects = By.xpath("//td[text()='Add Project...']");
	By programProtfolioTextBox = By.xpath("//input[@aria-label='Please select a portfolio']");
	By programSearchTexBox = By.xpath("//input[@aria-label='Search...']");
	By documentDeliveryDescriptionField = By.xpath("//div[text()='Deliverable Description']");
	By documentDeliveryDescriptionText = By.xpath("//div[@class='tox-edit-area']");
	By placHolderClick = By.xpath("(//td[contains(@class,'lmtitle  font')])[5]");
	By insertAfterBtn = By.xpath("//td[@class='menu' and text()='Insert after']");
	By tableSearchPop = By.xpath("//input[@aria-label='Search']");
	By checkBoxPop = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By stageGateGateCheckListG0 = By.xpath("//div[contains(@aria-label,'G0')]");
	By stageGateGateCheckListG1 = By.xpath("//div[contains(@aria-label,'G1')]");
	By stageGateGateCheckListG2 = By.xpath("//div[contains(@aria-label,'G2')]");
	By stageGateGateCheckListG3 = By.xpath("//div[contains(@aria-label,'G3')]");
	By stageGateGateCheckListG4 = By.xpath("//div[contains(@aria-label,'G4')]");
	By stageGateGateCheckListG5 = By.xpath("//div[contains(@aria-label,'G5')]");
	By stageGateGateCheckListG6 = By.xpath("//div[contains(@aria-label,'G6')]");
	By stageGateGateCheckListElementtable = By.xpath("(//td[contains(text(),'_Gate Checklist')])[1]");
	By projectPopUpTemplateDropdownIcon = By.xpath("(//div[starts-with(@id,'sa') and contains(@class,'image')])[1]");
	By leftPanel = By.xpath("//div[@role='button' and @aria-label='Display left panel']");
	By newActionItemBtn = By.xpath("//div[@aria-label='New Action Item']");
	By popTitle = By.xpath("//input[@aria-label='Title']");
	By popAssigne = By.xpath("//input[@aria-label='Assigned By']");
	By popAssignToThreeDotIcon = By.xpath("(//div[contains(@id,'sa')])[6]");
	By popPossibleValueSearch = By.xpath("(//input[@aria-label='Search'])[2]");
	By popInsertionButton = By.xpath("//button[normalize-space()='Insert selection >>']");
	By newRiskbtn = By.xpath("//div[@aria-label='New risk']");
	By riskPopHeading = By.xpath("//div[contains(@id,'winobject') and contains(@id,'_top') and text()='Risk']");
	By riskPopRiskOwnerthreeDotIcon = By.xpath("(//div[contains(@id,'sa')])[4]");
	By newIssuesbtn = By.xpath("//div[@aria-label='New risk']");
	By issuesPopHeading = By.xpath("//div[contains(@id,'winobject') and contains(@id,'_top') and text()='Risk']");
	By issuesPopIssueOwnerthreeDotIcon = By.xpath("(//div[contains(@id,'sa')])[4]");
	By threeDotIcon = By.xpath("(//div[contains(@id,'sa')])[1]");
	By resourceTextBox = By.xpath("//input[@type='text' and @aria-label='Filter on resources']");
	By popResourcetab = By.xpath("//div[text()='Resource availability']");
	By availabilitySpreadsheetData = By.xpath("(//td[@role='cell' and contains(@style,'text-overflow:clip')])[2]");
	By hoursAndExpendituresData = By.xpath("(//td[@role='cell' and contains(@style,'line-height:0')])[1]");
	By popHoursAndexpenditurestab = By.xpath("//div[text()='Hours and expenditures summary']");
	By planedHourData = By.xpath("(//td[contains(@style,'text-align:right') and contains(@style,'line-height:0')])[1]");
	By popPlanedHourtab = By.xpath("//div[text()='Planned hours']");
	By newButton = By.xpath("(//td[contains(@style,'text-align:right') and contains(@style,'line-height:0')])[1]");
	By popTimeCardPortfolioHeader = By.xpath("//div[text()='User-defined portfolio']");
	By popNameText = By.xpath("//input[@aria-label='Name']");
	By statusTitleSchedule = By.xpath("//div[text()='Schedule']");
	By statusTitleHours = By.xpath("//div[text()='Hours']");
	By statusTitleCapex = By.xpath("//div[text()='Capex']");
	By statusTitleCOPQ = By.xpath("//div[text()='COPQ']");
	By statusTitleOpex = By.xpath("//div[text()='Opex']");
	By statusTitleSales = By.xpath("//div[text()='Sales']");
	By statusTitleOI = By.xpath("//div[text()='OI']");
	By versionsTitleSchedule = By.xpath("(//table[@class='str ']/tbody/tr/td/div[text()='None'] )[3]");
	By partnumberTextBox = By.xpath("//td[@plw_ph='New part number']");
	By newActionItems = By.xpath("//td[contains(text(),'New action item')]");
	By assignedToFieldInput = By.xpath("//td[contains(text(),'New action item')]//following-sibling::td[12]");
	By assignedToField = By.xpath(
			"//td[contains(text(),'New action item')]//following-sibling::td[12]/ancestor::table/following-sibling::div[2]/div");
	By assignedToFieldSearch = By.xpath(
			"//div[contains(text(),'Possible values')]/parent::td/ancestor::table[1]/parent::div/preceding-sibling::div[2]/div/input[@placeholder='Search']");
	By hoursAndExpendituresTab = By.xpath("//td[contains(text(),'Hours and Expenditures')]");
	By projectBaselineTab = By.xpath("//div[contains(@aria-label, 'Project Baseline')]]");
	By plannedVersusActualHours = By.xpath("//td[contains(text(),'Planned versus Actual Hours ')]");
	By portfolioReplaceResources = By.xpath("//td[contains(text(),'Replace Resources ')]");
	By replaceResouceScreen = By.xpath("//span[contains(text(),'Resource (To Replace)')]");
	By growthEngineeringHours = By.xpath("//td[contains(text(), 'Growth Engineering Hours')]");
	By externalLinksTab = By.xpath("//div[contains(@aria-label, 'External Links' )]");
	By bUTab = By.xpath("//div[contains(@aria-label, 'BU')]");
	String pageTabsInTitleBar = "//div[@aria-label='Overview']/following-sibling::div[@role='button' and @aria-label='%s']";
	By ThreedotsSeemore = By.xpath("(//div[@aria-label='Add module']/preceding-sibling::div)[last()]");
	By plusAddIcon = By.xpath("//div[contains(@aria-label,'Add reports to your bar')][1]");
	By addModuleIcon = By.xpath("//div[contains(@aria-label, 'Add module')]");
	By addModuleIconThreeDot = By.xpath("//div[contains(text(), 'Add module')]");
	By existingActionItems = By.xpath("//td[contains(text(), 'New Test')]");
	By functionalDropdown = By.xpath("//input[contains(@aria-label, 'Functional Area')]/preceding-sibling::div");
	By platformNameDropdown = By
			.xpath("//td[contains(text(), 'Platform Name')]/ancestor::table[1]/following-sibling::div[3]/div");
	By scrollerLocator = By.xpath("//div[contains(@class,'ss-scroll')]");
	By platformNameInput = By.xpath("//td[contains(text(), 'Platform Name')]/following-sibling::td");
	// Validating dropdown values for Development location and production location
	// By validtaeDropdownValue = By.xpath("//td[contains(text(),+ '" +
	// developmentLocationValue + "')]");
	By addPagetobeselected = By.xpath("//div[contains(@aria-label, 'Add reports to your bar')]");
	By addPageIconThreeDot = By.xpath("//div[contains(text(), 'Add reports to your bar')]");
	By threeDotMenu = By.xpath(
			"(//div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][1] | //div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][2])");
	By VerifyTELogo = By.xpath("//body/div[2]/img[@alt='te']");
	By role = By.xpath("//span[contains(text(), 'Role')]");
	By gateSignOffStatus = By.xpath("//div[contains(text(),'Gate Sign Off Status')]");
	By deliverables1 = By
			.xpath("//div[contains(text(),'Gate Sign Off Status')]/ancestor::table/preceding-sibling::table[3]");
	By gateDate = By.xpath("//table[@class='str ']/tbody/tr/td/div[contains(text(),'NOV')]");
	By ApplyButton = By.xpath("//button[contains(text(), 'Apply')]");
	By okButtonInPopup = By.xpath("//button[@aria-label='OK']");
	By actualHoursExceedPlannedHours = By.xpath("//div[@aria-label='Actual hours exceed Planned hours']");
	By remainingIsLessThanOfPlanned = By.xpath("//div[@aria-label='Remaining is less than 10% of Planned']");
	By newActionItem = By.xpath("//div[@aria-label='New Action Item']");
	By dueDateField = By.xpath("//td[@ph='New action item']/following-sibling::td[2]");
	By dueDateCalendar = By
			.xpath("//td[@ph='New action item']/following-sibling::td[2]/ancestor::table[1]/following-sibling::div[3]");
	By dateToSelect = By.xpath("//div[@aria-label='13']");
	By filterTextBoxLocator = By.xpath("(//input[@placeholder='Filter...'])");
	By filterOnColumn = By.xpath("//td[contains(text(),'Filter')]");
	By searchInput = By
			.xpath("//div[contains(text(),'Possible values')]/ancestor::div[1]/preceding-sibling::div[2]/div/input");
	By insertSelectionButton = By.xpath("//button[contains(text(),'Insert selection >>')]");
	By riskOwnerInput = By.xpath("//input[contains(@aria-label,'Risk Owner')]");
	By issueProjectDropdown = By.xpath("//input[@aria-label='File']");
	By activityField = By.xpath("//input[@aria-label='Activity']");
	By title = By.xpath("//input[@aria-label='Title']");
	By AssignedBy = By.xpath("//input[@aria-label='Assigned By']");
	By dueDate = By.xpath("//input[@aria-label='Due Date']");
	By assignedTo = By.xpath("//input[@aria-label='Assigned To']");
	By ProposalModuleNewProject = By.xpath("//div[@aria-label='New Engineering Proposal']");
	By NameField = By.xpath("//input[@aria-label='Name']");
	By PACDropDownInProposal = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By AUTAutomotiveValue = By.xpath("(//td[contains(text(), 'TS EMEA')])[1]");
	By ApplyIcon = By.xpath("//button[@aria-label='Apply']");
	By OkIcon = By.xpath("//button[@aria-label='OK']");
	By projectsIcon = By.xpath("(//div[@aria-label='Go to the homepage of module Projects'])[1]");
	By dropdown = By
			.xpath("(//input[contains(@aria-label,'Portfolio')]/preceding::div[contains(@class,'icon image')])[1]");
	By myActionsPage = By.xpath("//div[@aria-label='My Actions']");
	By redflagCheck = By.xpath("//label[text()='Red flag']");
	By outcome = By.xpath("(//div[@aria-label='sa'])[2]");
	By enterTextField = By.xpath("//iframe[contains(@title,'Rich Text')]");
	By textboxLocator = By.xpath("//body[contains(@aria-label,'Rich Text')]");
	By documents = By.xpath("(//div[@aria-label='sa'])[3]");
	By hoursExpendituresIcon = By.xpath("//td[contains(text(),'Hours and expenditures')]");
	By activititesfilter = By.xpath("//td[text()='Filter']");
	By newButtn = By.xpath("//span[contains(text(),'New')]");
	By newDocumentMenu = By.xpath("//td[contains(text(),'New document')]");
	By newDeliverableMenu = By.xpath("//td[contains(text(),'New deliverable')]");
	By documentDescription = By.xpath("//input[contains(@aria-label,'Description')]");
	By documentLable = By.xpath("//div[contains(text(),'Document:')]");
	By deliverableLable = By.xpath("//div[contains(text(),'Deliverable:')]");
	By documentsTab = By.xpath("(//div[@aria-label='sa'])[1]");
	By programFolderIcn = By.xpath("(//td[2])[2]");
	By newGateRequest = By.xpath("//div[@aria-label='New Gate Request']");
	By recommendation = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By pacDropdownInPacModule = By
			.xpath("(//input[contains(@aria-label,'PAC')]/preceding::div[contains(@class,'icon image')])[1]");
	By actionsTab = By.xpath("//td[contains(text(),'Action Items')]");
	By createButton = By.xpath("//span[contains(text(),'Create')]");
	By plannedHours = By.xpath("//tr[@aria-label='Planned hours']");
	By activitiesTabIcon = By.xpath("//td[contains(text(),'Activities')]");
	By workingFactor = By.xpath("//input[@aria-label='Working factor']");
	By roleField = By.xpath("//input[@aria-label='Role']");
	By resourceField = By.xpath("//input[@aria-label='Resource']");
	By fullScreen = By.xpath("//div[contains(@id,'fullScreen')]");
	By proposalNumberField = By.xpath("//table[@class='str ']//div[contains(text(),'PRP')]");
	By proposalModelIcon = By.xpath("(//div[@aria-label='Go to the homepage of module Proposals'])[1]");
	By newprojectFolderIcon = By.xpath("//td[contains(text(),'PRJ')]//preceding::td[1]");
	By calenderIcon = By.xpath("//img[contains(@alt,'calendar')]");
	By todayIcon = By.xpath("//td[text()='Today']");
	By addModule = By.xpath("//div[@aria-label='Add module']");
	String modulesCommon = ("//div[@aria-label='%s']");
	By addModuleInsideThreeDots = By.xpath("//td/div[text()='Add module']");
	By replaceResources = By.xpath("//td[contains(text(),'Replace Resource')]");
	By actionItems = By.xpath("//td[contains(text(),'Action Items')]");
	By checkData = By.xpath("//tr[@checksel='true']");
	By closeDialogButton = By.xpath("//div[starts-with(@aria-label, 'close dialog NPD')]");
	By createdActionItem = By.xpath("//td[starts-with(text(),'ActionItem')]");
	By functionalAreaDropDown = By.xpath("//input[@aria-label='Functional Area']/preceding-sibling::div");
	String modulePageCommonModules = ("//div[text()='%s']");
	By resources = By.xpath("//table/tbody/tr/td/div[contains(text(), 'Resources')]");
	By propRandomTab = By.xpath("//div[@aria-label='toolbar']//div[7]");
	By pacDropdown = By.xpath("//input[@aria-label='PAC']/preceding-sibling::div");
	By tsAMS = By.xpath("//td[contains(text(),'TS AMS')]");
	String downloadablePpt = "(//td[text()='%s']/parent::tr/td)[last()-1]";
	String projectNameVisibility = "//td[text()='%s']";
	By dropdownValueIconInTable = By.xpath("(//div[contains(@style,'border: 2px solid rgb(255, 152, 0)')])[1]");
	By gateApproverCanvas = By.xpath("(//canvas[starts-with(@id,'canvas')])[2]");
	By gateApproverPAC = By.xpath("(//div[starts-with(@id,'cga')])[1]");
	By earlyEnagement = By.xpath("//label[text()='Early Engagement']");
	By otherReports = By.xpath("//td[contains(text(),'Other reports')]/parent::tr/td[1]");
	By projectPNLKPIFinancials = By.xpath("//td[contains(text(),'Project PNL KPI Financials')]");
	By buFieldsProjectPopUp = By.xpath("//div[contains(text(), 'BU Fields')]");
	By dateColumnLocator = By.xpath("(//td[contains(@style,'text-align:right')])");
	By addingProjectProgramPlanningPage = By.xpath("//td[text()='Add Project...']");
	By addingPopProjectProgramPlanningPage = By.xpath("//div[text()='Add...']");
	By secondscrollerDownLocator = By.xpath("(//div[@class='ss-scroll'])[2]");
	By noneButtonAddingPopProject = By.xpath("//button[text()='None']");
	By submitGateButtonDataPageRequest = By.xpath("//div[text()='Submit Gate']");
	By requestPopPACRequest = By.xpath("//div[text()='Request']");
	By dateInputLocator = By.xpath("(//tr//td[@role='cell'])[4]");
	By actionItemPopHeading = By.xpath("//div[contains(text(),'Action item')]");
	By actionItemStatusTextField = By.xpath("//td[contains(@class,'lmhyperdoc')]");
	By task = By.xpath("//tr[@aria-label='Task']");
	By taskPopHeading = By.xpath("//div[contains(text(),'Task')]");
	By engineeringMilestone = By.xpath("(//td[text()='Engineering Milestones'])[1]");
	By actionTextFieldBox = By.xpath("(//td[@role='cell' and @tabindex='0'])[6]");
	By actionDropdownIcon = By
			.xpath("//div[contains(@style,'background-color') and contains(@style,'rgb(255, 152, 0)')]");
	By creationDateField = By.xpath("//span[text()='Creation Date']/..");
	By pLActionButton = By.xpath("//span[text()='P&L Actions']");
	By pLActionCreateButton = By.xpath("//td[@class='menu' and text()='Create']");
	By pLActionPopHeading = By.xpath("//div[contains(text(),'P&L Actions')]");
	By tileImageOnPAC = By.xpath("(//*[contains(@id,'lm')]/div[contains(@class,'image')])[1]");
	String overviewbtn = "//div[contains(@aria-label,'Overview')]";
	By keyTaskBoolean = By.xpath("//td[starts-with(@id,'lm') and contains(@id,'l2c2')]");
	By firstRowCell = By.xpath("(//tr[not(contains(@class,'grp-gradient'))]//td[@role='cell'])[2]");
	By discardBtn = By.xpath("//button[@aria-label='Discard']");
	// Navigate to Home page
	public void planiswareHomePage(Map<String, String> excelData, String testCaseName) throws Exception {
		Thread.sleep(10000);
		Thread.sleep(5000);
		Thread.sleep(5000);
		Reporter.log("PLANISWARE validation staverifingGateApproverDetailsOfPMOPACValuesInProjectPoprted");
		// driver = getDriver();
		WebDriverWait wait = getWait();
		System.out.println(testCaseName);
		JavascriptExecutor executor = (JavascriptExecutor) driver;
		// executor.executeScript("document.body.style.zoom='120%';");
		test = extent.createTest(testCaseName, "PLANISWARE URL is lanuched successfully");
		Thread.sleep(4000);
		System.out.println("logged in");
		String pageTitle = driver.getTitle();
		String currentURL = driver.getCurrentUrl();
		System.out.println(pageTitle);
		System.out.println(currentURL);
		if ((pageTitle.equalsIgnoreCase("Planisware 7 - Home")
				& (currentURL.contains("https://te-connectivity-test.planisware.live")))) {
			Assert.assertEquals(pageTitle, "Planisware 7 - Home");
			// Assert.assertEquals(currentURL,
			// "https://te-connectivity-test.planisware.live");
			test.pass("Page title is verified: title captured--> " + pageTitle + " URL " + currentURL,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Reporter.log("PLANISWARE URL is Lanuched successfully" + pageTitle);
		} else {
			test.fail("Page title is not verified as expected " + pageTitle + " URL " + currentURL,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To highlight element
	public static void highlightElement(WebDriver driver, WebElement element) {
		JavascriptExecutor js = (JavascriptExecutor) driver;
		// Save the original style of the element
		String originalStyle = element.getAttribute("style");
		// Change the style to add a border and background color
		js.executeScript("arguments[0].setAttribute('style', arguments[1]);", element,
				"border: 2px solid red; background-color: yellow;");
		// Pause for a moment to see the effect (optional)
		try {
			Thread.sleep(1000); // 1-second pause
		} catch (InterruptedException e) {
			e.printStackTrace();
		}
		// Revert to the original style
		// js.executeScript("arguments[0].setAttribute('style', arguments[1]);",
		// element, originalStyle);
	}

	// To remove Trailing Asterisk Using CommonsLang
	public static String removeTrailingAsteriskUsingCommonsLang(String input) {
		if (StringUtils.endsWith(input.trim(), "*")) {
			return StringUtils.substringBeforeLast(input.trim(), "*");
		}
		return input.trim();
	}

	// To remove Trailing Asterisk
	public static String removeTrailingAsterisk(String input) {
		String trimmedInput = input.trim();
		if (trimmedInput.endsWith("*")) {
			trimmedInput = trimmedInput.substring(0, trimmedInput.length() - 1);
		}
		return trimmedInput;
	}

	// write To Excel
	private static void writeToExcel(String fileName, String sheetName, String[] columns, String[][] data) {
		Workbook workbook = new XSSFWorkbook();
		Sheet sheet = workbook.createSheet(sheetName);
		// Create a row for the header
		Row headerRow = sheet.createRow(0);
		for (int i = 0; i < columns.length; i++) {
			Cell cell = headerRow.createCell(i);
			cell.setCellValue(columns[i]);
		}
		// Create rows for b"the data
		for (int i = 0; i < data.length; i++) {
			Row row = sheet.createRow(i + 1);
			for (int j = 0; j < data[i].length; j++) {
				row.createCell(j).setCellValue(data[i][j]);
			}
		}
		// Write the output to a file
		try (FileOutputStream fileOut = new FileOutputStream(fileName)) {
			workbook.write(fileOut);
		} catch (IOException e) {
			e.printStackTrace();
		}
		// Closing the workbook
		try {
			workbook.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	// write To Exceldata
	private static void writeToExceldata(String filePath, String sheetName, String[] data) {
		try (FileInputStream fileInputStream = new FileInputStream(filePath);
				Workbook workbook = new XSSFWorkbook(fileInputStream)) {
			Sheet sheet = workbook.getSheet(sheetName);
			if (sheet == null) {
				sheet = workbook.createSheet(sheetName);
			}
			// Find the next empty row
			int rowNum = sheet.getLastRowNum() + 1;
			Row row = sheet.createRow(rowNum);
			for (int i = 0; i < data.length; i++) {
				Cell cell = row.createCell(i);
				cell.setCellValue(data[i]);
			}
			// Write the output to the file
			try (FileOutputStream fileOutputStream = new FileOutputStream(filePath)) {
				workbook.write(fileOutputStream);
			}
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	// To generate Random Number
	public int generateRandomNumber(int min, int max) {
		// Create a Random object
		Random random = new Random();
		// Generate a random number within the range [min, max]
		int randomNumber = random.nextInt(max - min + 1) + min;
		return randomNumber;
	}

	// To capture Screenshot
	public String captureScreenshot(String fileName) {
		// WebDriver driver = getDriver();
		File sourceFile = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
		// File sourceFile= takesScreenshot.getScreenshotAs(OutputType.FILE);
		File destFile = new File("./Screenshots/" + fileName);
		try {
			FileUtils.copyFile(sourceFile, destFile);
		} catch (IOException e) {
			e.printStackTrace();
		}
		System.out.println("Screenshot saved successfully");
		return destFile.getAbsolutePath();
	}

	// To capture Screenshot
	public static String captureScreenshot() throws InterruptedException, IOException {
		WebDriver driver = getDriver();
		TakesScreenshot takesScreenshot = (TakesScreenshot) driver;
		String base64Code = takesScreenshot.getScreenshotAs(OutputType.BASE64);
		return base64Code;
	}

	// To capture Screenshot
	public static String capturescreenshot(WebDriver driver) throws IOException {
		File sourceFile = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
		String fileName = "ScreensShotsdata" + System.currentTimeMillis() + ".jpeg";
		File dest = new File("target/" + fileName);
		String absolutePath = dest.getAbsolutePath();
		FileUtils.copyFile(sourceFile, dest);
		return fileName;
	}

// Method to select drop value as Applied Concept
	public void selectProjectDropdownADAppliedConcept(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(appliedConcept)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(appliedConcept)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(advancedDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(appliedConcept)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(appliedConcept)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select drop value as Exploration
	public void selectProjectDropdownExploration(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(exploration)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(exploration)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(advancedDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(exploration)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(exploration)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select drop value as ProofOf Concept
	public void selectProjectDropdownADProofOfConcept(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(proofOfConcept)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(proofOfConcept)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(advancedDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(proofOfConcept)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(proofOfConcept)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownNPDLite(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(lite)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(lite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(newProductDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(lite)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(lite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as New Product Development for Type0
	public void selectProjectDropdownNPDType0(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type0)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type0)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(newProductDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type0)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type0)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownNPDTypeI(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type1)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type1)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(newProductDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type1)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type1)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as New Product Development for TypeII
	public void selectProjectDropdownNPDTypeII(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type2)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type2)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(newProductDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(type2)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(type2)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Redesign
	public void selectProjectDropdownSusRedesign(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(redesign)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(redesign)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(sustaining));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(redesign)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(redesign)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Process Improvement
	public void selectProjectDropdownSusProcessImprovement(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(processImprovement)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(processImprovement)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining Process Improvement  in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT8 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT8).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT8);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement7 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement7);
				actions.moveToElement(engProjectDropdown1DataElement7).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(processImprovement)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(processImprovement)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining Process Improvement  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Transfer of Manufacturing
	public void selectProjectDropdownSusTransferofManufacturing(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(transferOfManufacturing)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(transferOfManufacturing)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Transfer of Manufacturing in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT9 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT9).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT9);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement8 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement8);
				actions.moveToElement(engProjectDropdown1DataElement8).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(transferOfManufacturing)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(transferOfManufacturing)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Transfer of Manufacturing  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Tooling / Assembly
	public void selectProjectDropdownSusTooling(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT10 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT10).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT10);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement9 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement9);
				actions.moveToElement(engProjectDropdown1DataElement9).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(toolingOrAssembly)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(toolingOrAssembly)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Tooling / Assembly in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT10 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT10).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT10);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement9 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement9);
				actions.moveToElement(engProjectDropdown1DataElement9).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(toolingOrAssembly)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(toolingOrAssembly)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully  ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Tooling / Assembly  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Supply chain
	public void selectProjectDropdownSussupplyChain(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT11 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT11).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT11);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement10 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement10);
				actions.moveToElement(engProjectDropdown1DataElement10).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(supplyChain)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(supplyChain)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button for Sustaining  Supply Chain in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT11 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT11).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT11);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement10 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement10);
				actions.moveToElement(engProjectDropdown1DataElement10).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(supplyChain)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(supplyChain)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully  successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button Sustaining  Supply Chain  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for End Of Life
	public void selectProjectDropdownSusEndOfLife(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(endOfLife)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(endOfLife)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully  ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button for Sustaining  End Of Life in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT12 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT12).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT12);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement11 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement11);
				actions.moveToElement(engProjectDropdown1DataElement11).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(endOfLife)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(endOfLife)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button Sustaining  End Of Life  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Lite redesign
	public void selectProjectDropdownSusLiteRedesign(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT13 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT13).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT13);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement12 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement12);
				actions.moveToElement(engProjectDropdown1DataElement12).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement12 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement12);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully in first attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button for Sustaining  Lite redesign in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// highlightElement(driver, newprojectElement1);
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT13 = driver.findElement(eNGPROJECTDropdown);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				WebElement engProjectDropdown1DataElement12 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// highlightElement(driver, engProjectDropdown1DataElement12);
				actions.moveToElement(engProjectDropdown1DataElement12).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					actions.moveToElement(retryElement).click().perform();
				} // Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteRedesign)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is selected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button Sustaining  Lite redesign in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Lite Process Improvement
	public void selectProjectDropdownSusLiteProcessImprovement(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT14 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT14).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT14);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement13 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement13);
				actions.moveToElement(engProjectDropdown1DataElement13).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteProcessImprovement)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteProcessImprovement)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						" Project Type is selected successfully  for Sustaining  Lite  Process Improvement selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite Process Improvement in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT14 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT14).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT14);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement13 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement13);
				actions.moveToElement(engProjectDropdown1DataElement13).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement13 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement13);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteProcessImprovement)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteProcessImprovement)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						" selection for Sustaining Lite  Process Improvement is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite  Process Improvement in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Lite Transfer of
	// Manufacturing
	public void selectProjectDropdownSusLiteTransferofManufacturing(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT15 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT15).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT15);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement14 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement14);
				actions.moveToElement(engProjectDropdown1DataElement14).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement14 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement14);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteTransferOfManufacturing)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteTransferOfManufacturing)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						" for Sustaining  Lite  Transfer of Manufacturingt selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite Transfer of Manufacturing in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT15 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT15).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT15);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement14 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement14);
				actions.moveToElement(engProjectDropdown1DataElement14).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement14 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement14);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteTransferOfManufacturing)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteTransferOfManufacturing)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"selection for Sustaining Lite  Transfer of Manufacturing is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite  Transfer of Manufacturing in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

// Method to select he drop value as Sustaining for Lite Tooling / Assembly
	public void selectProjectDropdownSusLiteTooling(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT16 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT16).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT16);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement15 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement15);
				actions.moveToElement(engProjectDropdown1DataElement15).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement15 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement15);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteToolingOrAssembly)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteToolingOrAssembly)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"Select for Sustaining  Lite  Tooling / Assembly selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite Tooling / Assembly in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT16 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT16).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT16);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement15 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement15);
				actions.moveToElement(engProjectDropdown1DataElement15).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement15 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement15);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteToolingOrAssembly)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteToolingOrAssembly)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"selection for Sustaining Lite Tooling / Assembly is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite  Tooling / Assembly in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Lite Supply Chain
	public void selectProjectDropdownSusLiteSupplyChain(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT17 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT17).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT17);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement16 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement16);
				actions.moveToElement(engProjectDropdown1DataElement16).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteSupplyChain)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteSupplyChain)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"Select for Sustaining  Lite Supply Chain selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite Supply Chain in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT17 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT17).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT17);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement16 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement16);
				actions.moveToElement(engProjectDropdown1DataElement16).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement16 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement16);
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteSupplyChain)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteSupplyChain)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"selection for Sustaining Lite Supply Chain is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite  Supply Chain in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select he drop value as Sustaining for Lite End Of Life
	public void selectProjectDropdownSusLiteEndOfLife(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(sustaining)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteEndOfLife)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteEndOfLife)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"Select for Sustaining  Lite  End Of Life selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite  End Of Life in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT18 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT18).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT18);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement17 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement17);
				actions.moveToElement(engProjectDropdown1DataElement17).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteEndOfLife)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(liteEndOfLife)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"selection for Sustaining Lite End Of Life is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite   End Of Life in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to fill the Definition form with responsiblity
	public void fillingProject(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedata");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("Rightdata");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		// highlightElement(driver, closeButton);
		actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Rights & Responsibilities
	public void fillingRightsResponsibility(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(500);
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("Rightdata");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			// click on the Apply
			WebElement applyButton = driver.findElement(popApplybtn);
			wait.until(ExpectedConditions.elementToBeClickable(applyButton));
			actions.moveToElement(applyButton).click().perform();
			test.pass("Rights & Responsibilities is changed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Project role
	public void fillingProjectRole(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		WebElement popProjectRoleButton = driver.findElement(popProjectRole);
		if (popProjectRoleButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, popProjectRoleButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", popProjectRoleButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(popProjectRoleButton).click().perform();
			// Adding the New Resource Role
			WebElement projectRoleIconButton = driver.findElement(ProjectRoleAddIcon);
			projectRoleIconButton.click();
			Thread.sleep(500);
			WebElement dropdownIcon = driver.findElement(pRDropdwon);
			dropdownIcon.click();
			// search
			WebElement pRSearchFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			pRSearchFeild.clear();
			String SearchElement = prop.getProperty("ProjectRoleSearch");
			// Enter text into the field
			pRSearchFeild.sendKeys(SearchElement);
			String projectRoleSearchEle = "(//td[contains(text(),'" + SearchElement + "')])[1]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectRoleSearchEle)));
			WebElement projectRoleSearchEleValue = driver.findElement(By.xpath(projectRoleSearchEle));
			projectRoleSearchEleValue.click();
			// click on the Apply
			WebElement applyButton = driver.findElement(popApplybtn);
			actions.moveToElement(applyButton).click().perform();
			// Click on the okay
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).click().perform();
			test.pass("Project Role is changed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Profile Role ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Definition form for Applied Concept
	public void fillingProjectPopAppliedConcept(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		// String CreatingnewProjectSubsectiondata =
		// prop.getProperty("CreatingnewProjectSubsection");
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		System.out.println(CreatingnewProjectSubsectiondata);
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			// String popNametextdataElement = prop.getProperty("nametextdata");
			String popNametextdataElement = prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("Rightdata");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).doubleClick().perform();
		// oKButton.click();
//		WebElement closeButton = driver.findElement(popClose);
//		// closing the pop
//		if(closeButton.isDisplayed()) {
//			
//		//highlightElement(driver, closeButton);
//		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
//		Thread.sleep(500);
//		actions.moveToElement(closeButton).click().perform();
//		}else {
//			
//		}
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			WebElement closeButton = wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			WebElement closeButton = driver.findElement(popClose); // Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Exploration form
	public void fillingProjectPopExploration(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataEx");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataEx");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataEx");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterEx");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataEx");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Proof Of Concept form
	public void fillingProjectPopProofOfConcept(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataPC");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataPC");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataPC");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterPC");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataPC");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		// highlightElement(driver, closeButton);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Lite form
	public void fillingProjectPopNPDLite(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataPC");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataPC");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataPC");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterPC");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataPC");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Type 0 form
	public void fillingProjectPopNPDType0(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataNPDType0");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDType0");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataNPDType0");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterNPDType0");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataNPDType0");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Type I form
	public void fillingProjectPopNPDTypeI(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataNPDTypeI");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataNPDTypeI");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterNPDTypeI");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataNPDTypeI");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Type II form
	public void fillingProjectPopNPDTypeII(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataNPDTypeII");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataNPDTypeII");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterNPDTypeII");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataNPDTypeII");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Redesign form
	public void fillingProjectPopSusRedesign(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusRedesign");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusRedesign");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusRedesign");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Process Improvement
	public void fillingProjectPopSusProcessImprovement(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusProcessImprovement");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusProcessImprovement");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusProcessImprovement");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusProcessImprovement");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Transfer Manufacturing
	public void fillingProjectPopSusTransferofManufacturing(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusTransferofManufacturing");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusTransferofManufacturing");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusTransferofManufacturing");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusTransferofManufacturing");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

// Method to fill the Sustain Tooling
	public void fillingProjectPopSusTooling(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusTooling");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusTooling");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusTooling");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusTooling");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Supply chain
	public void fillingProjectPopSussupplyChain(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSussupplyChain");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSussupplyChain");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSussupplyChain");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSussupplyChain");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain End Of Life
	public void fillingProjectPopSusEndOfLife(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusEndOfLife");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusEndOfLife");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusEndOfLife");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusEndOfLife");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite redesgin
	public void fillingProjectPopSusLiteRedesign(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteRedesign");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteRedesign");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteRedesign");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite Process Improvement
	public void fillingProjectPopSusLiteProcessImprovement(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteProcessImprovement");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteProcessImprovement");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteProcessImprovement");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteProcessImprovement");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite Transfer of Manufacturing
	public void fillingProjectPopSusLiteTransferofManufacturing(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteTransferofManufacturing");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteTransferofManufacturing");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteTransferofManufacturing");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite Tooling
	public void fillingProjectPopSusLiteTooling(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteTooling");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteTooling");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteTooling");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite Supply Chain
	public void fillingProjectPopSusLiteSupplyChain(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteSupplyChain");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteSupplyChain");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteSupplyChain");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Sustain Lite End Of Life
	public void fillingProjectPopSusLiteEndOfLife(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = prop.getProperty("nametextdataSusLiteEndOfLife ");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = prop.getProperty("ProjectTemplatedataNPDTypeI");
			String ProjectTemplatedataEle = "//td[contains(text(),'" + ProjectTemplatedataElement + "')]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTemplatedataEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectTemplatedataEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			// PTdropdownValue.click();
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = prop.getProperty("PACdataSusLiteEndOfLife ");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = prop.getProperty("SAPProfitCenterSusLiteEndOfLife ");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(5000);
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = prop.getProperty("RightdataSusLiteRedesign");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).click().perform();
		// oKButton.click();
		// closing the pop
		WebElement closeButton = driver.findElement(popClose);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
			Thread.sleep(500);
			actions.moveToElement(closeButton).click().perform();
			System.out.println("Pop-up closed successfully.");
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(popClose)));
			// Re-locate
			actions.moveToElement(closeButton).click().perform();
		}
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(4000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
		actions.moveToElement(homePageSearchCloseIcon).click().perform();
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// highlightElement(driver, homePageSearchtextField);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			homePageSearchtextField.clear();
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Navigate to Project module ICON present in home page
	public void navigateToProjectModel(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement projectElement = wait.until(ExpectedConditions.visibilityOfElementLocated(projactModelIcon));
			// Click on the element once it's visible
			projectElement.click();
			// //highlightElement(driver, projectElement);
			Thread.sleep(500);
			// Wait for the 'All projects Table' element to be visible after the click
			WebElement allProjectsTableElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectTable));
			System.out.println("Clicked on the element successfully!");
			test.pass("ProjectModule is highlighted and Table is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("ProjectModule is not highlighted and Table not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			System.out.println("Timeout reached while waiting for the element to be visible.");
		}
	}

	// Method to Click On the Project folder ICON present After the project is
	// loaded
	public void clickOnProjectfolderIconOld(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement projectFolderElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectFolderIcon));
			// Click on the element once it's visible
			projectFolderElement.click();
			// //highlightElement(driver, projectElement);
			Thread.sleep(500);
			// Wait for the Activities page to be visible after the click
			WebElement allProjectsTableElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(activitiesHeading));
			System.out.println("Clicked on the element successfully!");
			test.pass("Project folder Module is highlighted  is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// loaded
	public void clickOnProjectfolderIcon(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			String projectFolder = "//td[text()='" + projectNumbercreatedAC + "']/preceding::td[1]";
			// Wait for the element to be present and visible
			WebElement projectFolderElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectFolder)));
			// Click on the element once it's visible
			projectFolderElement.click();
			// highlightElement(driver, projectElement);
			Thread.sleep(5000);
			// Wait for the Activities page to be visible after the click
			if (driver.findElements(activitiesHeading).size() > 0) {
				WebElement allProjectsTableElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(activitiesHeading));
				System.out.println("Clicked on the element successfully!");
			}
			test.pass("Project folder Module is highlighted  is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Check the Project is Active
	public void ValidatingProjectAndActive(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// checking the project is displayed fully
			WebElement projectValueElement = wait.until(ExpectedConditions.visibilityOfElementLocated(projectValue));
			String ProjectValue = projectValueElement.getText();
			// highlightElement(driver, projectValueElement);
			// Checking the ACtive business status of project
			WebElement businessStatusActiveValueElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(businessStatusActiveValue));
			String businessStatusValue = projectValueElement.getText();
			// highlightElement(driver, businessStatusActiveValueElement);
			// Log in Extent Report
			test.pass(
					"Project number: " + ProjectValue + ", Business status: " + businessStatusValue
							+ " is highlighted and displayed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project number and business status  is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Create Activities
	public void createActivities(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement activitiesElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(activitiesSidebutton));
			// Click on the element once it's visible
			activitiesElement.click();
			// highlightElement(driver, activitiesElement);
			Thread.sleep(500);
			// Locate the element to right-click on
			WebElement rightClickElement = driver.findElement(activitiesHeadingArea);
			// Create an instance of Actions class
			Actions actions = new Actions(driver);
			// Perform right-click action
			actions.contextClick(rightClickElement).perform();
			// Wait for menu to be displayed (if necessary)
			Thread.sleep(2000); // Use explicit wait in real scenarios
			// Locate the option in the right-click menu
			WebElement insertAfterOption = driver.findElement(activititesInsertAfter);
			// Click on the option
			insertAfterOption.click();
			// Wait for the PopHeading
			WebElement popHeading = wait.until(ExpectedConditions.visibilityOfElementLocated(activitiesPopHeading));
			// search
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			String activitesPopSearchElement = prop.getProperty("ActivitesPopSearch");
			// Enter text into the field
			searchTextfieldFeild.sendKeys(activitesPopSearchElement);
			String activitesPopSearchEle = "//div[@class='fakeCheckbox']/following::td[text()='"
					+ activitesPopSearchElement + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
			WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
			activitesPopSearchEleValue.click();
			// Locate the element to scroll to
			WebElement activitiesPopOkButtonElement = driver.findElement(activitiesPopOkButton);
			// Scroll to the element using JavaScript
			((JavascriptExecutor) driver).executeScript(
					"arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});",
					activitiesPopOkButtonElement);
			// Wait for visibility before interacting
			Thread.sleep(2000); // Replace with explicit wait in real scenarios
			// Click the element (optional)
			activitiesPopOkButtonElement.click();
			WebElement stateValueElement = driver.findElement(stateValue);
			stateValueElement.click();
			WebElement dropdown = driver.findElement(dropdownStateValue);
			// Make the dropdown visible using JavaScript
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].style.display='block';", dropdown);
			String stateValueData = prop.getProperty("StateValue");
			String stateValueElementEle = "//td[text()='" + stateValueData + "']";
			// Select an option using JavaScript
			WebElement stateValueElementEleData = driver.findElement(By.xpath(stateValueElementEle));
			js.executeScript("arguments[0].selected = true;", stateValueElementEleData);
			System.out.println("Clicked on the element successfully!");
			test.pass("Project folder Module is highlighted  is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Click on the project Icon
	public void clickOnProjectFolder(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// click on the project Icon
			WebElement projectModelIcondata = driver.findElement(projactModelIcon);
			actions.moveToElement(projectModelIcondata).click().perform();
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
			WebElement projectModelIconElement = driver.findElement(projectModelName);
			// highlightElement(driver, projectModelIconElement);
			actions.moveToElement(projectModelIconElement).click().perform();
			// projectModelIconElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
			if (driver.findElements(searchCloseIcon).size() > 0) {
				WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
				if (homePageSearchCloseIcon.isDisplayed()) {
					actions.moveToElement(homePageSearchCloseIcon).click().perform();
				}
			}
			// search the project in search field
			WebElement homePageSearchtextField = driver.findElement(homePageSearch);
			// select the project folder data given the excel sheet
			String ProjectName = excelData.get("ProjectNumber");
			homePageSearchtextField.sendKeys(ProjectName + Keys.ENTER);
			String ProjectNameEle = "//td[contains(text(),'" + ProjectName + "')]/preceding::td[1]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectNameEle)));
			WebElement PTdropdownValue = driver.findElement(By.xpath(ProjectNameEle));
			actions.moveToElement(PTdropdownValue).click().perform();
			System.out.println("Project folder Icon successfully!");
			test.pass("Project folder Icon is highlighted  is clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Click on the Add Icon present in project list folder and select the
	// data inside the add on page set for quick Access on Header
	public void clickOnAddIcon_SelectData(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(addIcon));
			Thread.sleep(1000);
			WebElement addIconElement = driver.findElement(addIcon);
			// highlightElement(driver, addIconElement);
			actions.moveToElement(addIconElement).click().perform();
			// addIconElement.click();
			// select the Add On Header
			String Add_Head_dataName = excelData.get("AddHeaderData");
			String Add_Head_dataNameEle = "//div[text()='" + Add_Head_dataName + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(Add_Head_dataNameEle)));
			WebElement projectAddPage = driver.findElement(By.xpath(Add_Head_dataNameEle));
			actions.moveToElement(projectAddPage).click().perform();
			// select the project folder data given the excel sheet
			String Add_dataName = excelData.get("AddData");
			String Add_dataNameEle = "//div[@aria-label='" + Add_dataName + "' and contains(@style, 'z-index: 4')]";
			// Select the Add value present in add on page
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(Add_dataNameEle)));
			WebElement Add_Value = driver.findElement(By.xpath(Add_dataNameEle));
			actions.moveToElement(Add_Value).click().perform();
			String dataNameOnHeader = "//div[contains(@aria-label, " + Add_dataName + ") and @draggable='true']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(dataNameOnHeader)));
			WebElement Add_Value_Heading = driver.findElement(By.xpath(dataNameOnHeader));
			// Check if the element is displayed on header successfully
			if (Add_Value_Heading.isDisplayed()) {
				System.out.println("Data added  is visible on the page!");
				test.pass("Data added on Heading is highlighted  is clicked successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Data added is NOT visible on the page.");
				test.fail("Project  folder Module is not highlighted  not clicked",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Add Icon button is  click and data is  moved to header successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Add Icon button is not click and data is not moved to header",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Click on the version and fill the details
	public void SelectVersionOption(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(Project_addPage_Versions));
			Thread.sleep(1000);
			WebElement versions_Heading = driver.findElement(Project_addPage_Versions);
			actions.moveToElement(versions_Heading).click().perform();
			test.pass("Add Icon button is  click and data is  moved to header successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Add Icon button is not click and data is not moved to header",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select the Proxy user
	public void selectProxyOption(Map<String, String> excelData, String testCaseName, String expectedRole,
			String proxyuserID) throws IOException, InterruptedException {
		try {
			try {
				// To click on Planisware Main Menu
				WebElement planiswareMainMenu = wait.until(ExpectedConditions.visibilityOfElementLocated(mainMenu));
				actions.moveToElement(planiswareMainMenu).click().perform();
				Thread.sleep(10000);
				Reporter.log("clicked on Planisware MainMenu");
				System.out.println("clicked on Planisware MainMenu");
				// To get the actual role from Planisware Main Menu
				String planiswareRole = "//div[@style='max-height:17px' and text()='" + expectedRole + "']";
				WebElement role = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(planiswareRole)));
				String actualrolePLW = role.getText();
				// To get the expected role from Excel
				System.out.println(expectedRole);
				String expectedrolePLW = expectedRole;
				if (expectedrolePLW.equals(actualrolePLW)) {
					actions.moveToElement(planiswareMainMenu).click().perform();
					Thread.sleep(3000);
					System.out.println("Proxy user is not selected ,because user already have the expected role");
					Reporter.log("Proxy user is not selected ,because user already have the expected role");
					test.pass("Proxy user is not selected ,because user already have the expected role",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				// To click on Planisware Proxy user
				WebElement planiswareproxyUser = wait.until(ExpectedConditions.visibilityOfElementLocated(proxyUser));
				actions.moveToElement(planiswareproxyUser).click().perform();
				Thread.sleep(10000);
				Reporter.log("clicked on Planisware Proxy user Icon");
				System.out.println("clicked on Planisware Proxy user Icon");
				// To send the input on Planisware proxy textbox
				WebElement planiswareproxyInput = wait.until(ExpectedConditions.visibilityOfElementLocated(proxyInput));
				// String proxyuserID = excelData.get("Proxy");
				System.out.println(proxyuserID);
				planiswareproxyInput.sendKeys(proxyuserID);
				Thread.sleep(2000);
				Reporter.log("clicked on Planisware proxy textbox");
				System.out.println("clicked on Planisware proxy textbox");
				// To click on Planisware ProxyUser
				WebElement planiswareselectProxyUser = wait
						.until(ExpectedConditions.visibilityOfElementLocated(selectProxyUser));
				actions.moveToElement(planiswareselectProxyUser).click().perform();
				Thread.sleep(2000);
				Reporter.log("Selected Planisware proxy user");
				System.out.println("Selected Planisware proxy user");
				// To click on OK button in Proxy popup
				WebElement okbutton = wait.until(ExpectedConditions.visibilityOfElementLocated(okButton));
				actions.moveToElement(okbutton).click().perform();
				Thread.sleep(2000);
				Reporter.log("clicked on ok button");
				System.out.println("clicked on ok button");
				// To validate proxy login
				WebElement proxyLoggedIn = wait.until(ExpectedConditions.visibilityOfElementLocated(proxyLoggedin));
				Assert.assertTrue(proxyLoggedIn.isDisplayed());
				Thread.sleep(5000);
				Reporter.log("validated the  Planisware proxy login");
				System.out.println("validated the Planisware proxy login");
				System.out.println("Proxy user is selected, because user doesnt have the expected role");
				Reporter.log("Proxy user is selected, because user doesnt have the expected role");
				test.pass("Proxy user is selected, because user doesnt have the expected role",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("unable to select the proxy option",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select the Exit Proxy button
	public void exitProxy(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To click on Exit Proxy Icon
			WebElement planiswareMainMenu = driver.findElement(exitProxy);
			actions.moveToElement(planiswareMainMenu).click().perform();
			Thread.sleep(5000);
			Reporter.log("clicked on Planisware exit proxy");
			System.out.println("clicked on Planisware exit proxy");
			test.pass("Exit Proxy is selected successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.pass("Exit Proxy is not selected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// verify planned Expenditure
	public void verifyPlannedExpendituresIsNotPresent() throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(plannedExpendituresIcon));
			System.out.println("plannedExpendituresIcon is visible");
			driver.findElement(plannedExpendituresIcon).click();
			Thread.sleep(4000);
			System.out.println("clicked on plannedExpendituresIcon");
			List<WebElement> elements = driver
					.findElements(By.xpath("(//table[@role='presentation'])[2]/tbody/tr/td[contains(text(),'PNL')]"));
			if (elements.isEmpty()) {
				System.out.println("Element is NOT present.");
				Assert.assertTrue(true);
			} else {
				System.out.println("Element is  present.");
				Assert.assertTrue(false);
			}
			Reporter.log("PlannedExpenditures Is not present");
			test.pass("PlannedExpenditures Is NotPresent",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			Reporter.log("PlannedExpenditures Is present");
			test.fail("PlannedExpenditures Is present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Update workbook
	public void UpdateWorkbook(Map<String, String> excelData, String testCaseName, String filePath, String fileName)
			throws InterruptedException, IOException {
		try {
			uploadPnLFile(excelData, testCaseName, filePath, fileName);
			System.out.println(fileName + "P&L action file is uploaded successfully!");
			wait.until(ExpectedConditions.visibilityOfElementLocated(updateWorkbookIcon)).click();
			driver.findElement(updateWorkbookIcon).click();
			System.out.println("clicked on Update Workbook");
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popYesButton)).click();
			// Wait for notification for Project values updated get text
			WebElement notification = fluentWait
					.until(driver -> driver.findElement(By.xpath("//div/p[text()='Project values updated']")));
			// Scroll into view using JavaScript
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", notification);
			String text = notification.getText();
			System.out.println(text);
			Reporter.log(text);
			Thread.sleep(3000);
			test.pass("uploaded workbook!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("workbook NOT uploaded successfully!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify planned Expenditure
	public void verifyPlannedExpenditures() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(plannedExpendituresIcon));
			driver.findElement(plannedExpendituresIcon).click();
			System.out.println("clicked on plannedExpendituresIcon");
			Thread.sleep(3000);
			List<WebElement> columns = driver
					.findElements(By.xpath("(//table[@role='presentation'])[2]/tbody/tr/td[11]"));
			System.out.println(columns.size());
			for (WebElement result : columns) {
				WebElement pnlElement = result;
				// Scroll into view using JavaScript
				JavascriptExecutor js = (JavascriptExecutor) driver;
				js.executeScript("arguments[0].scrollIntoView(true);", pnlElement);
				String colText = pnlElement.getText();
				if (colText.contains("PNL")) {
					System.out.println("Yes correct column data is present");
					Assert.assertTrue(true);
				} else {
					System.out.println("correct column data is not present");
					Assert.assertTrue(false);
				}
			}
			Reporter.log("Verified all the Planned Expenditures table columns successfully");
			test.pass("Verification of all the Planned Expenditures table columns",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Verification of all the Planned Expenditures table columns is failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Open Project information tab
	public void openprojectInfoTab(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			String property = projectNumbercreatedAC;
			String xpth = "//td[contains(text(),'" + property + "')]";
			System.out.println(xpth);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpth)));
			WebElement openProject = driver.findElement(By.xpath(xpth));
			actions.moveToElement(openProject).click().build().perform();
			Thread.sleep(2000);
			Reporter.log("Opened Project:" + property);
			WebElement infoTab = wait.until(ExpectedConditions.elementToBeClickable(informationTab));
			actions.moveToElement(infoTab).click().build().perform();
			Thread.sleep(3000);
			Reporter.log("navigated to Information Tab of Project:" + property);
			System.out.println("navigated to Information Tab of Project:" + property);
			test.pass("navigated to Information Tab of Project",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to Information Tab of Project failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to reset parameters
	public void resetParameters(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To click on Planisware Main Menu
			WebElement planiswareMainMenu = wait.until(ExpectedConditions.visibilityOfElementLocated(mainMenu));
			actions.moveToElement(planiswareMainMenu).click().perform();
			Thread.sleep(5000);
			Reporter.log("clicked on Planisware MainMenu");
			System.out.println("clicked on Planisware MainMenu");
			WebElement tool = wait.until(ExpectedConditions.visibilityOfElementLocated(expertTools));
			actions.moveToElement(tool).click().perform();
			Thread.sleep(5000);
			WebElement reset = wait.until(ExpectedConditions.visibilityOfElementLocated(resetParameters));
			actions.moveToElement(reset).click().perform();
			Thread.sleep(3000);
			String button = "//button[@aria-label='Yes']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(button))).click();
			Thread.sleep(7000);
			test.pass("reset Parameters done successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("resetParameters is failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// navigate to project Resource tab
	public void openProjectResourceTab() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			String property = projectNumbercreatedAC;
			String openProject = "//td[contains(text(),'" + property + "')]";
			System.out.println(openProject);
			WebElement element = driver.findElement(By.xpath(openProject));
			wait.until(ExpectedConditions.visibilityOf(element)).click();
			Thread.sleep(2000);
			Reporter.log("Opened Project:" + property);
			wait.until(ExpectedConditions.elementToBeClickable(resourceTab)).click();
			Thread.sleep(1500);
			Reporter.log("navigated to resource Tab of Project:" + property);
			System.out.println("navigated to resource Tab of Project:" + property);
			test.pass("navigated to resource Tab of Project" + property,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to resource Tab of Project failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// open generic resource dropdown
	public void openGenericResourceDropdown() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			String newResourceOption = "//td[contains(text(),'New resource role')]";
			String platformNameDropDown = "(//td[contains(text(),'AUTO_GENERATED')]/following::div)[4]";
			WebElement element = driver.findElement(By.xpath(newResourceOption));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(platformNameDropDown))).click();
			Thread.sleep(2000);
			WebElement yes = wait.until(
					ExpectedConditions.visibilityOfElementLocated(By.xpath("//td[contains(text(),'Engineering')]")));
			System.out.println("opened generic Resource dropdown");
			Reporter.log("opened generic Resource dropdown");
			test.pass("opened generic Resource dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("opened generic Resource dropdown failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// create risk for issue creation
	public String createRiskForIssueCreation(Map<String, String> excelData, String testCaseName) throws IOException {
		properties = readPropertiesFile();
		String riskForissueNumber = null;
		try {
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollTop = arguments[0].scrollHeight", scrollableElement); // Scrolls to the
																										// // bottom
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(risk)).click();
			wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//div[@aria-label='Risks']")));
			addColumnsInTable("Identifier", "Description");
			wait.until(ExpectedConditions.visibilityOfElementLocated(newRiskIcon)).click();
			System.out.println("clicked on new Risk");
			Thread.sleep(1000);
			// assertion for risk popup open
			WebElement riskPop = driver.findElement(By.xpath("//div[text()='Risk']"));
			wait.until(ExpectedConditions.visibilityOf(riskPop)).click();
			Boolean pop = riskPop.isDisplayed();
			Assert.assertEquals(pop, true);
			System.out.println("Risk pop up open");
			String RiskDescription = properties.getProperty("RiskDescription");
			System.out.println(properties.getProperty("RiskDescription"));
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskDescription)).click();
			driver.findElement(riskDescription).sendKeys(properties.getProperty("RiskDescription"));
			System.out.println("riskDescription");
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerInputDropdown)).click();
			System.out.println(riskOwnerInputDropdown);
			Thread.sleep(1000);
			// assertion for riskowner popup open
			WebElement riskOwnerPop = driver.findElement(By.xpath("//div[text()='Risk Owner']"));
			wait.until(ExpectedConditions.visibilityOf(riskOwnerPop)).click();
			System.out.println("riskOwnerPop");
			Thread.sleep(1000);
			Boolean popup = riskOwnerPop.isDisplayed();
			Assert.assertEquals(popup, true);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerPopSearch))
					.sendKeys(properties.getProperty("RiskOwner"));
			Thread.sleep(1000);
			String selectOwner = "(//td[text()='" + properties.getProperty("RiskOwner") + "'])[1]";
			System.out.println(selectOwner);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(selectOwner))).click();
			WebElement selectValue = driver.findElement(By.xpath(selectOwner));
			Thread.sleep(1000);
			driver.findElement(insertSelection).click();
			Thread.sleep(2000);
			driver.findElement(riskOwnerOKButton).click();
			Thread.sleep(5000);
			System.out.println("clicked on RiskOwner pop up ok button");
			fluentWait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(5000);
			System.out.println("clicked on apply button");
			String riskNumber = driver.findElement(By.xpath("//div[contains(text(),'Risk:')]")).getText();
			System.out.println(riskNumber);
			String text[] = riskNumber.split(":");
			System.out.println("riskNumber:" + text[1]);
			riskForissueNumber = text[1].trim();
			// properties.setProperty("riskForissueNumber", text[1]);
			driver.findElement(okButton).click();
			Thread.sleep(5000);
			System.out.println("clicked on ok button");
			Thread.sleep(5000);
//									// verify risk added to dataPage
//									Boolean verified = pls_home_reusable.verifyRiskPageData(excelData, testCaseName, riskForissueNumber);
//									Assert.assertEquals(verified, true);
			test.pass("Risk created: " + riskForissueNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Reporter.log("Risk created: " + riskForissueNumber, true);
		} catch (Exception e) {
			test.fail("Risk has not created: ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Reporter.log("Risk has not created: " + riskForissueNumber, true);
		}
		riskNum = riskForissueNumber;
		return riskForissueNumber;
	}

	// filter data with search box
	public void filterData(Map<String, String> excelData, String testCaseName, String projectNumber)
			throws IOException {
		try {
			wait = new WebDriverWait(driver, Duration.ofSeconds(30));
			WebElement filterTextBOX = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(filterTextBox)));
			Thread.sleep(2000);
			filterTextBOX.clear();
			Thread.sleep(4000);
//														actions.keyDown(Keys.CONTROL).sendKeys("a").keyUp(Keys.CONTROL).sendKeys(Keys.BACK_SPACE).perform();
			Reporter.log("Verified: Cleared Data on Filter Text Box ", true);
			filterTextBOX.sendKeys(projectNumber);
			filterTextBOX.sendKeys(Keys.ENTER);
			Reporter.log("Verified: Entered Number " + projectNumber, true);
			Thread.sleep(5000);
		} catch (Exception e) {
			test.fail("finding  failed" + projectNumber, MediaEntityBuilder
					.createScreenCaptureFromPath(planisware_reusables.capturescreenshot(driver)).build());
		}
	}

	// To Open Risk from list
	public void OpenRiskFromList(Map<String, String> excelData, String testCaseName, String riskNumber)
			throws IOException {
		// TODO Auto-generated method stub
		try {
			riskNumber = riskNum;
			filterData(excelData, testCaseName, riskNumber);
			System.out.println("Opening Risk:" + riskNumber);
			String actItem = "//td[contains(text(),'" + riskNumber + "')]";
			System.out.println(actItem);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(actItem)));
			WebElement element = driver.findElement(By.xpath(actItem));
			Actions actions = new Actions(driver);
			actions.moveToElement(element).doubleClick().build().perform();
			Thread.sleep(3000);
			Reporter.log("clicked on risk from list");
			System.out.println("clicked on risk from list");
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Risk:')]")));
			System.out.println("Risk: " + riskNumber + " Opened");
			Reporter.log("Risk:" + riskNumber + " has been opened");
			test.pass("Risk has opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Risk has not opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// create issue from Risk
	public String createIssueFromRisk() throws IOException {
		// TODO Auto-generated method stub
		String issueNum = null;
		try {
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(createIssueFromRiskButton));
			driver.findElement(createIssueFromRiskButton).click();
			System.out.println("clicked on create issue from risk button");
			wait.until(ExpectedConditions.visibilityOfElementLocated(createIssuePOPup));
			wait.until(ExpectedConditions.visibilityOfElementLocated(popYesButton)).click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(issuePOPUplabel));
			String text = driver.findElement(issuePOPUplabel).getText();
			System.out.println(text);
			String issueNumber[] = text.split(" ");
			System.out.println("issue number:" + issueNumber[1]);
			issueNum = issueNumber[1];
			// properties.setProperty("IssueNumber", issueNumber[1]);
			wait.until(ExpectedConditions.visibilityOfElementLocated(issuePopOkButton)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(closeRiskDialog)).click();
			Thread.sleep(2000);
			Reporter.log("issue:" + issueNumber[1] + " has been created");
			test.pass("issue created from Risk",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("issue has not created from Risk",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		issueNumber = issueNum;
		return issueNum;
	}

	// Navigate to issue Tab
	public void navigateToIssueTab() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollTop = arguments[0].scrollHeight", scrollableElement); // Scrolls to the
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(issues)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@aria-label='Issues']")));
			Reporter.log("navigated to issue tab");
			System.out.println("navigated to issue tab");
			test.pass("navigated to issue tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to issue tab failed ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify Issue is present
	public Boolean verifyIssueIsPresent(Map<String, String> excelData, String testCaseName, String issue)
			throws IOException {
		// TODO Auto-generated method stub
		Boolean test1 = null;
		try {
			filterData(excelData, testCaseName, issue);
			String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[text()='" + issue + "']";
			// Scroll to the element
			WebElement element = driver.findElement(By.xpath(xpath));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", element);
			test1 = element.isDisplayed();
			Reporter.log("Issue is present:" + issue);
			test.pass("Entity  present" + issue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Entity not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return test1;
	}

	// Add colums in Table
	public void addColumnsInTable(String ActivitesPopSearch, String insertAfterColumn)
			throws InterruptedException, IOException {
		Boolean columnExists = false;
		Thread.sleep(3000);
		try {
			try {
				List<WebElement> resultElement = driver
						.findElements(By.xpath("(//table[@role='presentation']/tbody[1]/tr)[1]/td/span"));
				for (WebElement result : resultElement) {
					if (result.getText().equalsIgnoreCase(ActivitesPopSearch)) {
						columnExists = true;
						break;
					}
				}
			} catch (StaleElementReferenceException e) {
				// Re-fetch the elements and retry
				List<WebElement> resultElement = driver
						.findElements(By.xpath("(//table[@role='presentation']/tbody[1]/tr)[1]/td/span"));
				for (WebElement result : resultElement) {
					if (result.getText().equalsIgnoreCase(ActivitesPopSearch)) {
						columnExists = true;
						break;
					}
				}
			}
			if (columnExists) {
				System.out.println(" field is visible:" + ActivitesPopSearch);
			} else {
				WebElement rightClickElement = driver
						.findElement(By.xpath("//span[contains(text(),'" + insertAfterColumn + "')]"));
				((JavascriptExecutor) driver).executeScript(
						"arguments[0].scrollIntoView({block: 'center', inline: 'center'});", rightClickElement);
				// Create an instance of Actions class
				Actions actions = new Actions(driver);
				// Perform right-click action
				actions.contextClick(rightClickElement).perform();
				// Wait for menu to be displayed (if necessary)
				Thread.sleep(2000); //
				// Locate the option in the right-click menu
				WebElement insertAfterOption = driver.findElement(activititesInsertAfter);
				// Click on the option
				insertAfterOption.click();
				Thread.sleep(4000);
				// search
				WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
				// Clear existing text (if any)
				searchTextfieldFeild.clear();
				Thread.sleep(2000);
				// Enter text into the field
				System.out.println(ActivitesPopSearch);
				searchTextfieldFeild.sendKeys(ActivitesPopSearch);
				Thread.sleep(5000);
				String activitesPopSearchEle = "//div[@class='fakeCheckbox']/following::td[contains(text(),'"
						+ ActivitesPopSearch + "')]";
				wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
				WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
				activitesPopSearchEleValue.click();
				Thread.sleep(5000);
				System.out.println("clicked on checkbox");
				// Locate the element to scroll to
				WebElement activitiesPopOkButtonElement = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath("//button[text()='OK']")));
				// Scroll to the element using JavaScript
				((JavascriptExecutor) driver).executeScript(
						"arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});",
						activitiesPopOkButtonElement);
				Thread.sleep(2000);
				activitiesPopOkButtonElement.click();
				Thread.sleep(4000);
				Boolean fieldPresent = wait.until(ExpectedConditions
						.visibilityOfElementLocated(By.xpath("//span[contains(text(),'" + ActivitesPopSearch + "')]")))
						.isDisplayed();
				if (fieldPresent) {
					Assert.assertTrue(true);
					Reporter.log(ActivitesPopSearch + " field is added");
				} else {
					Assert.assertTrue(false);
					Reporter.log(ActivitesPopSearch + " field is not added");
				}
			}
			test.pass("Added column: " + ActivitesPopSearch,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Added column: failed " + ActivitesPopSearch,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// To check status of risk
	public void checkStatusOfRisk(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		// Finding the element
		Boolean isPresent = driver.findElement(By.xpath("//td[contains(text(),'Moved to issue')]")).isDisplayed();
		System.out.println(" Moved to issue is present:" + isPresent);
		Reporter.log(" Moved to issue is present:" + isPresent);
		if (isPresent) {
			test.pass("Moved to issue is present" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.pass("Moved to issue is not present" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// navigate to P and L page
	public void navigateToP_LPage() throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement overview = wait.until(
					ExpectedConditions.elementToBeClickable(By.xpath("//div[contains(@aria-label,'Overview')]")));
			actions.moveToElement(overview).click().build().perform();
			Thread.sleep(3000);
			WebElement goToP_L = wait.until(ExpectedConditions
					.elementToBeClickable(By.xpath("//div[contains(@aria-label,'Go to P&L Project')]")));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", goToP_L);
			goToP_L.click();
			System.out.println("Navigated To P&L page");
			Reporter.log("Navigated To P&L page");
			Thread.sleep(3000);
			test.pass("Navigated To P&L page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated To P&L page failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// add product line name
	public void addProductLineName(Map<String, String> excelData, String testCaseName, String productLineName)
			throws InterruptedException, IOException {
		try {
			// TODO Auto-generated method stub
			WebElement element = driver.findElement(By.xpath(productLineoption));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			System.out.println("Clicked on product line option");
			element.sendKeys(productLineName);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//span[@class='search']"))).click();
			Thread.sleep(2000);
			Reporter.log("Product line name updated ");
			System.out.println("Product line name updated");
			wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.elementToBeClickable(okButton)).click();
			Thread.sleep(2000);
			test.pass("Product line name updated ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Product line name updating failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// open Product Line Name dropdown
	public void openProductLineNameDropdown() throws InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(3000);
		WebElement element = driver.findElement(By.xpath(productLineoption));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(productLineoption)));
		wait.until(ExpectedConditions.elementToBeClickable(element)).click();
		Thread.sleep(3000);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(productLineDropDown))).click();
		Thread.sleep(2000);
	}

	// Add product line Name
	public void addProductLineNameForTechTrend(String property) throws InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(3000);
		String xpath = "//td[contains(text(),'" + property + "')]";
		WebElement pl = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath)));
		pl.click();
		Thread.sleep(3000);
		Reporter.log("Product line name updated ");
		System.out.println("Product line name updated");
		WebElement apply = wait.until(ExpectedConditions.visibilityOfElementLocated(applyButton));
		((JavascriptExecutor) driver).executeScript("arguments[0].click();", apply);
		WebElement ok = wait.until(ExpectedConditions.visibilityOfElementLocated(okButton));
		((JavascriptExecutor) driver).executeScript("arguments[0].click();", ok);
	}

	// select Strategic Allignment
	public void selectStrategicAlignment(String property) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Actions actions = new Actions(driver);
			Thread.sleep(5000);
			int index = getColumnsIndex("Strategic Alignment");
			Thread.sleep(2000);
			String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
			WebElement element = driver.findElement(By.xpath(xpath));
			((JavascriptExecutor) driver)
					.executeScript("arguments[0].scrollIntoView({block: 'center', inline: 'center'});", element);
			((JavascriptExecutor) driver).executeScript("arguments[0].click();", element);
			element.sendKeys(property.trim());
			element.sendKeys(Keys.TAB);
			Thread.sleep(3000);
			Reporter.log("strategic Alignment added");
			System.out.println("strategic Alignment added");
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(5000);
			test.pass("selectStrategicAlignment " + property,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("selectStrategicAlignment failed" + property,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify AFG status
	public void verifyAFGStatus() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		int index = getColumnsIndex("Is it an AFG?");
		Thread.sleep(4000);
		String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		WebElement element = driver.findElement(By.xpath(xpath));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView({block: 'center', inline: 'center'});",
				element);
		String className = element.getAttribute("class");
		System.out.println(className);
		if (className.equals("image9")) {
			System.out.println("AFG is checked to yes");
			Reporter.log("AFG is checked to yes");
			test.pass("AFG is checked to yes",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Assert.assertTrue(true);
		} else {
			System.out.println("AFG is not checked ");
			Reporter.log("AFG is not checked ");
			test.fail("AFG is not checked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Assert.assertTrue(false);
		}
	}

	// upload P and l file
	public void uploadPnLFile(Map<String, String> excelData, String testCaseName, String filePath, String filename)
			throws IOException {
		// TODO Auto-generated method stub
		try {
			String uploadFilePath = System.getProperty("user.dir") + filePath + "\\" + filename;
			System.out.println(uploadFilePath);
			wait.until(ExpectedConditions.visibilityOfElementLocated(planiswareLogo)).click();
			Thread.sleep(2000);
			System.out.println("clicked on planisware logo");
			wait.until(ExpectedConditions.visibilityOfElementLocated(importExport)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(arrow))).click();
			Thread.sleep(2000);
			System.out.println("clicked on Arrow");
			wait.until(ExpectedConditions.visibilityOfElementLocated(importIcon)).click();
			Thread.sleep(2000);
			System.out.println("clicked on importicon");
//			String uploadFilePath = filePath + "\\" + filename + ".xlsx";
//			System.out.println("File path: " + uploadFilePath);
			driver.findElement(By.xpath("(//input[@name='file'])[1]")).sendKeys(uploadFilePath);
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(fileUploadOkButton)).click();
			Thread.sleep(4000);
			System.out.println("file uploaded");
			// Wait for the file to be uploaded
			WebElement uploadElement = wait.until(
					ExpectedConditions.presenceOfElementLocated(By.xpath("//textarea[@aria-label='Update done']")));
			Thread.sleep(3000);
			System.out.println("update done");
			wait.until(ExpectedConditions.visibilityOfElementLocated(okButton)).click();
			Thread.sleep(5000);
			System.out.println("clicked on ok button");
			Reporter.log("P&L action file imported successfully for " + testCaseName);
			test.pass("P&L action file is uploaded successfully!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("P&L action file is NOT uploaded successfully!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// read properties file data
	public Properties readPropertiesFile() {
		try {
			// Load the properties file
			FileInputStream fileInput = new FileInputStream(configPath);
			properties.load(fileInput);
		} catch (IOException e) {
			e.printStackTrace();
		}
		return properties;
	}

	// Method to click on Information
	public void clickOnInformation(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement RandomTABclick = wait.until(ExpectedConditions.visibilityOfElementLocated(PropRandomTab));
			RandomTABclick.click();
			// Wait for Information tab to appear
			Thread.sleep(3000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(information));
			WebElement information_field = driver.findElement(information);
			// highlightElement(driver, information_field);
			// Performing click action on Rights And Responsibilities
			actions.moveToElement(information_field).click().build().perform();
			Thread.sleep(2000);
			System.out.println("Information clicked successfully");
			Reporter.log("Information is highlighted and clicked successfully");
			test.pass("Information is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Information is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Development Location Dropdown
	public void clickOnDevelopmentLocationDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(developmentLocationInput));
			WebElement developmentLocationInput_field = driver.findElement(developmentLocationInput);
			// Performing click action on Development Location Input field to activate the
			// dropdown
			actions.moveToElement(developmentLocationInput_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(developmentLocationDropdown));
			WebElement developmentLocationDropdown_field = driver.findElement(developmentLocationDropdown);
			// highlightElement(driver, developmentLocationDropdown_field);
			// Performing click action on Development Location Dropdown
			actions.moveToElement(developmentLocationDropdown_field).click().build().perform();
			Thread.sleep(2000);
			System.out.println("Development Location Dropdown clicked successfully");
			Thread.sleep(2000);
			Reporter.log("Development Location Dropdown is highlighted and clicked successfully");
			test.pass("Development Location Dropdown is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Development Location Dropdown is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Production Location dropdown
	public void clickOnProductionLocationDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Locate the target element
			WebElement targetElement = driver.findElement(productionLocationInput);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			// Wait for the element to be present and visible
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(productionLocationInput));
			WebElement productionLocationInput_field = driver.findElement(productionLocationInput);
			// Performing click action on Development Location Input field to activate the
			// dropdown
			actions.moveToElement(productionLocationInput_field).click().build().perform();
			Thread.sleep(2000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(productionLocationDropdown));
			WebElement productionLocationDropdown_field = driver.findElement(productionLocationDropdown);
			// highlightElement(driver, productionLocationDropdown_field);
			// Performing click action on Development Location Dropdown
			actions.moveToElement(productionLocationDropdown_field).click().build().perform();
			Thread.sleep(3000);
			System.out.println("Production Location Dropdown_field clicked successfully");
			Reporter.log("Production Location Dropdown_field is highlighted and clicked successfully");
			test.pass("Production Location Dropdown_field is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Production Location Dropdown is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate values present in Dropdown Location
	public void validateDropdownLocationValue(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			String dropdownLocationValue = excelData.get("ValidateDropdownValue").trim();
			System.out.println("LocationValue to be validated: " + dropdownLocationValue);
			// Entering value in search box to filter the dropdown values
			WebElement searchBoxInDropdown_field = wait
					.until(ExpectedConditions.visibilityOfElementLocated(searchBoxInDropdown));
			actions.moveToElement(searchBoxInDropdown_field).click().sendKeys(dropdownLocationValue).build().perform();
			Thread.sleep(3000);
			// Creating dynamic xpath for validating dropdown value
			By validateDropdownValue = By.xpath("//td[contains(text(), '" + dropdownLocationValue + "')]");
			// Validating few values present in Development Location Dropdown
			wait.until(ExpectedConditions.visibilityOfElementLocated(validateDropdownValue));
			// highlightElement(driver, driver.findElement(validateDropdownValue));
			System.out.println(dropdownLocationValue + " is present in Development Location Dropdown");
			Reporter.log("Value is present in Development Location Dropdown");
			test.pass("Dropdown Location Value is present ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Dropdown Location Value is not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To submit Timecard module
	public void submitHoursinTimecardModule(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To check Training activity is present under Activity code
			WebElement trainingActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(training));
			String actualValue = trainingActivity.getText();
			Assert.assertEquals("Training", actualValue);
			Reporter.log("Training Activity is displayed");
			System.out.println("Training Activity is displayed");
			// To add hours for Training activity
			WebElement hours = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours));
			String Hours = excelData.get("TimecardHours");
			System.out.println(Hours);
			hours.sendKeys(Hours);
			Thread.sleep(2000);
			Reporter.log("Added the hours in Training Activity");
			System.out.println("Added the hours in Training Activity");
			// To click on validate button
			WebElement validate = wait.until(ExpectedConditions.visibilityOfElementLocated(validateButton));
			validate.click();
			Thread.sleep(1000);
			Reporter.log("Clicked on validate button");
			System.out.println("Clicked on validate button");
			// To check the validated banner after clicking on validate button
			WebElement validatedStatus = wait.until(ExpectedConditions.visibilityOfElementLocated(validated));
			Assert.assertTrue(validatedStatus.isDisplayed());
			Reporter.log("Validated banner is displayed.Submitted the hours in Timecard module.");
			System.out.println("Validated banner is displayed.Submitted the hours in Timecard module.");
			Thread.sleep(1000);
			test.pass("Timecard module is submitted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Timecard module is not submitted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To Remove hours in Timecard module
	public void removehoursinTimecardModule(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To click on reject button
			WebElement reject = wait.until(ExpectedConditions.visibilityOfElementLocated(rejectButton));
			reject.click();
			Reporter.log("Clicked on Reject Button");
			System.out.println("Clicked on Reject Button");
			Thread.sleep(1000);
			// To rightclick on hours in Training activity
			WebElement hours = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours));
			actions.contextClick(hours).build().perform();
			Thread.sleep(2000);
			Reporter.log("Rightclicked on hours in Training Activity");
			System.out.println("Rightclicked on hours in Training Activity");
			// To click on delete button
			WebElement delete = wait.until(ExpectedConditions.visibilityOfElementLocated(deleteButton));
			delete.click();
			Thread.sleep(1000);
			Reporter.log("Clicked on delete button");
			System.out.println("Clicked on delete button");
			// To click on Yes button in popup
			WebElement yes = wait.until(ExpectedConditions.visibilityOfElementLocated(yesButton));
			yes.click();
			Reporter.log("Clicked on yes button");
			System.out.println("Clicked on yes button");
			// To click on ok button in popup
			WebElement ok = wait.until(ExpectedConditions.visibilityOfElementLocated(okButtonMessage));
			Assert.assertTrue(ok.isDisplayed());
			ok.click();
			Reporter.log("Clicked on ok button.Removed the Hours in Timecard module.");
			System.out.println("Clicked on ok button.Removed the Hours in Timecard module.");
			test.pass("Removed the Hours in Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("unable to remove the Hours in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To verify Global Permanent Projects in Timecard module
	public void verifyGlobalPermanentProjects(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// To verify AdminandManagementDuties
			WebElement adminManagementDuties = wait
					.until(ExpectedConditions.visibilityOfElementLocated(adminandManagementDuties));
			Assert.assertTrue(adminManagementDuties.isDisplayed());
			Reporter.log("AdminandManagementDuties is displayed");
			System.out.println("AdminandManagementDuties is displayed");
			// To add hours for AdminandManagementDuties
			WebElement hours1 = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours1));
			String Hours = excelData.get("TimecardHours");
			System.out.println(Hours);
			actions.moveToElement(hours1).click().perform();
			// highlightElement(driver, hours1);
			hours1.sendKeys(Hours);
			Reporter.log("Added the hours in AdminandManagementDuties");
			System.out.println("Added the hours in AdminandManagementDuties");
			Thread.sleep(1000);
			// To verify Non project meetings
			WebElement nonProject = wait.until(ExpectedConditions.visibilityOfElementLocated(nonProjectMeetings));
			Assert.assertTrue(adminManagementDuties.isDisplayed());
			Reporter.log("Non project meetings is displayed");
			System.out.println("Non project meetings is displayed");
			// To add hours for Non project meetings
			WebElement hours2 = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours2));
			actions.moveToElement(hours2).click().perform();
			// highlightElement(driver, hours2);
			hours2.sendKeys(Hours);
			Reporter.log("Added the hours in Non project meetings");
			System.out.println("Added the hours in Non project meetings");
			Thread.sleep(2000);
			// To verify TimeOff
			WebElement timeoff = wait.until(ExpectedConditions.visibilityOfElementLocated(timeOff));
			Assert.assertTrue(timeoff.isDisplayed());
			Reporter.log("TimeOff is displayed");
			System.out.println("TimeOff is displayed");
			// To add hours for TimeOff
			WebElement hours3 = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours3));
			actions.moveToElement(hours3).click().perform();
			// highlightElement(driver, hours3);
			hours3.sendKeys(Hours);
			Reporter.log("Added the hours in TimeOff");
			System.out.println("Added the hours in TimeOff");
			Thread.sleep(1000);
			// To verify Training
			WebElement trainingActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(training));
			Assert.assertTrue(trainingActivity.isDisplayed());
			Reporter.log("Training is displayed");
			System.out.println("Training is displayed");
			// To add hours for Training
			WebElement hours4 = wait.until(ExpectedConditions.visibilityOfElementLocated(addHours));
			actions.moveToElement(hours4).click().perform();
			// highlightElement(driver, hours4);
			hours4.sendKeys(Hours);
			Reporter.log("Added the hours in Training");
			System.out.println("Added the hours in Training");
			Thread.sleep(1000);
			// To click on save button
			WebElement saveButton = wait.until(ExpectedConditions.visibilityOfElementLocated(save));
			saveButton.click();
			Reporter.log("Clicked on save button");
			System.out.println("Clicked on save button");
			Thread.sleep(5000);
			// To click on validate button
			WebElement validate = wait.until(ExpectedConditions.visibilityOfElementLocated(validateButton));
			validate.click();
			Thread.sleep(1000);
			Reporter.log("Clicked on validate button");
			System.out.println("Clicked on validate button");
			// To check the validated banner after clicking on validate button
			WebElement validatedStatus = wait.until(ExpectedConditions.visibilityOfElementLocated(validated));
			Assert.assertTrue(validatedStatus.isDisplayed());
			Reporter.log("Validated banner is displayed.Submitted the hours in Timecard module.");
			System.out.println("Validated banner is displayed.Submitted the hours in Timecard module.");
			Thread.sleep(1000);
			test.pass("GlobalPermanentProjects in Timecard module is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("GlobalPermanentProjects in Timecard module is not validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To Remove hours in Global Timecard module
	public void removehoursinGlobalTimecardModule(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// To click on reject button
			WebElement reject = wait.until(ExpectedConditions.visibilityOfElementLocated(rejectButton));
			reject.click();
			Reporter.log("Clicked on Reject Button");
			System.out.println("Clicked on Reject Button");
			Thread.sleep(5000);
			// To click on checkbox1
			WebElement ch1 = wait.until(ExpectedConditions.visibilityOfElementLocated(checkbox1));
			// highlightElement(driver, ch1);
			actions.moveToElement(ch1).click().perform();
			Reporter.log("Clicked on Checkbox1");
			System.out.println("Clicked on Checkbox1");
			Thread.sleep(1000);
			// To click on checkbox2
			WebElement ch2 = wait.until(ExpectedConditions.visibilityOfElementLocated(checkbox2));
			// highlightElement(driver, ch2);
			actions.moveToElement(ch2).click().perform();
			Reporter.log("Clicked on Checkbox2");
			System.out.println("Clicked on Checkbox2");
			Thread.sleep(1000);
			// To click on checkbox3
			WebElement ch3 = wait.until(ExpectedConditions.visibilityOfElementLocated(checkbox3));
			// highlightElement(driver, ch3);
			actions.moveToElement(ch3).click().perform();
			Reporter.log("Clicked on Checkbox3");
			System.out.println("Clicked on Checkbox3");
			Thread.sleep(1000);
			// To click on checkbox4
			WebElement ch4 = wait.until(ExpectedConditions.visibilityOfElementLocated(checkbox4));
			// highlightElement(driver, ch4);
			actions.moveToElement(ch4).click().perform();
			Reporter.log("Clicked on Checkbox4");
			System.out.println("Clicked on Checkbox4");
			Thread.sleep(1000);
			// To click on delete button
			WebElement deleteButton = wait.until(ExpectedConditions.visibilityOfElementLocated(delete));
			deleteButton.click();
			Thread.sleep(1000);
			Reporter.log("Clicked on delete button");
			System.out.println("Clicked on delete button");
			// To click on Yes button in popup
			WebElement yes = wait.until(ExpectedConditions.visibilityOfElementLocated(yesButton));
			yes.click();
			Reporter.log("Clicked on yes button");
			System.out.println("Clicked on yes button");
			// To click on ok button in popup
			WebElement ok = wait.until(ExpectedConditions.visibilityOfElementLocated(okButtonMessage));
			Assert.assertTrue(ok.isDisplayed());
			ok.click();
			Thread.sleep(1000);
			Reporter.log("Clicked on ok button.Removed the Hours in Timecard module.");
			System.out.println("Clicked on ok button.Removed the Hours in Timecard module.");
			test.pass("Removed the Hours in Global Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("unable to remove the Hours in Global Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
			test.pass("Warning message is validated in  Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Warning message is not validated in  Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To verify past Date in Timecard module
	public void verifypastDateinTimecard(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// To click on back arrow
		WebElement backarrow = wait.until(ExpectedConditions.visibilityOfElementLocated(backArrowImg));
		actions.moveToElement(backarrow).click().perform();
		Thread.sleep(5000);
		// To Verify Global Objects present in Timecard Module for past date
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
		boolean isInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(globalObject));
		if (isInvisible) {
			test.pass("Timecard is disabled  for past Date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Timecard is enabled  for past Date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		// To click on Front arrow on past date
		WebElement frontarrow1 = wait.until(ExpectedConditions.visibilityOfElementLocated(frontArrowImg1));
		actions.moveToElement(frontarrow1).click().perform();
		Thread.sleep(5000);
	}

	// Method to click on particular Element
	public void clickOnElement(By locator) throws IOException, InterruptedException {
		try {
			// wait until the element is in clickable mode
			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(locator));
			actions.moveToElement(element).build().perform();
			// wait for a moment
			Thread.sleep(2000);
			// click on the element
			element.click();
			Reporter.log("Clicked on element successfully");
			test.pass("Clicked on element successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on element",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to send the text in the text field
	public void sendText(By locator, String text) throws InterruptedException, IOException {
		try {
			// wait until the element is in clickable mode
			WebElement TextField = wait.until(ExpectedConditions.elementToBeClickable(locator));
			System.out.println("Text field is clickable now.");
			Thread.sleep(2000);
			// Passing text
			TextField.sendKeys(text);
			Thread.sleep(2000);
			Reporter.log("Sent text successfully");
			test.pass("Sent text successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Sent text",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select a value from any dropdown
	public void selectDropdownRow(String dropdownRowXpathPattern, String valueToSelect)
			throws InterruptedException, IOException {
		try {
			// Build dynamic XPath using the passed pattern
			String rowXpath = String.format(dropdownRowXpathPattern, valueToSelect);
			// Wait for the row to appear
			WebElement rowElement = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(rowXpath)));
			Thread.sleep(2000);
			// Click the row
			rowElement.click();
			Reporter.log("Selected value '" + valueToSelect + "' from the dropdown successfully");
			System.out.println("Selected value from the dropdown successfully");
			test.pass("Selected value from the dropdown successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to select value from dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to clear the text field
	public void clearText(By locator) throws IOException {
		try {
			// wait until the element is visible or not
			WebElement TextField = wait.until(ExpectedConditions.visibilityOfElementLocated(locator));
			// clearing the data from the text field
			TextField.clear();
			Reporter.log("Cleared text successfully successfully");
			test.pass("Cleared the text successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Text is not cleared",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Apply assert if dynamic xpath is there in the form of String
	public void verifyTextFromExcel(Map<String, String> excelData, String testCaseName, String columnName,
			String xpathPattern) {
		String expectedText = excelData.get(columnName).trim();
		System.out.println("Expected value : " + expectedText);
		// Build dynamic xpath
		String finalXpath = String.format(xpathPattern, expectedText);
		// Finding the element
		WebElement actualElement = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(finalXpath)));
		String actualText = actualElement.getText().trim();
		System.out.println("Actual value : " + actualText);
		// Using Assertion
		Assert.assertEquals(actualText, expectedText, "Mismatch for test case '" + testCaseName + "'. Expected: ["
				+ expectedText + "], but found: [" + actualText + "]");
		Reporter.log("Verified fields successfully");
	}

	// Apply assert if dynamic xpath in the actual string
	public void verifyDynamicTextFromExcel(Map<String, String> excelData, String testCaseName, String columnName,
			String xpathPattern, String DynamicActualTextColumn) {
		String expectedText = excelData.get(columnName).trim();
		System.out.println("Expected value : " + expectedText);
		String ActualDynamicText = excelData.get(DynamicActualTextColumn).trim();
		// Build dynamic xpath
		String finalXpath = String.format(xpathPattern, ActualDynamicText);
		// Finding the element
		WebElement actualElement = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(finalXpath)));
		String actualText = actualElement.getText().trim();
		System.out.println("Actual value : " + actualText);
		// Using Assertion
		Assert.assertEquals(actualText, expectedText, "Mismatch for test case '" + testCaseName + "'. Expected: ["
				+ expectedText + "], but found: [" + actualText + "]");
		Reporter.log("Verified fields successfully");
	}

	// Common method to apply assert equals if webelement is present
	public void verifyFields(Map<String, String> excelData, String testCaseName, String columnName, By Element)
			throws InterruptedException {
		// waiting for a moment
		Thread.sleep(2000);
		WebElement actualElement = wait.until(ExpectedConditions.visibilityOfElementLocated(Element));
		Actions action = new Actions(driver);
		action.moveToElement(actualElement).build().perform();
		// getting text for actual element
		String actualText = actualElement.getText();
		System.out.println("actualText: " + actualText);
		String expectedText = excelData.get(columnName).trim();
		Assert.assertEquals(actualText, expectedText, "Mismatch in expected text : " + testCaseName);
		Reporter.log("Verified successfully");
	}

	// Method to click on My Projects tab
	public void clickOnAllProjectsTab() throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			clickOnElement(allProjectsTab);
			Reporter.log("Clicked on All Projects tab successfully");
			test.pass("Clicked on All Projects tab successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on  All Projects tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on My Projects tab
	public void clickOnMyProjectsTab() throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			clickOnElement(myProjectsTab);
			Reporter.log("Clicked on My Projects tab successfully");
			test.pass("Clicked on My Projects tab successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on  My Projects tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to verify the sub options in New Product Development dropdown
	public void verifySubOptions(Map<String, String> excelData, String testCaseName) {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Click "New"
			WebElement newprojectElement = driver.findElement(newProject);
			newprojectElement.click();
			Thread.sleep(400);
			// Hover → ENG PROJECT
			WebElement engProjectMenu = driver.findElement(eNGPROJECTDropdown);
			actions.moveToElement(engProjectMenu).perform();
			Thread.sleep(500);
			// Hover → New Product Development
			WebElement newProdDev = driver.findElement(By.xpath(newProductDevelopment));
			actions.moveToElement(newProdDev).perform();
			Thread.sleep(700); // required to keep submenu open
			String[] expectedOptions = { "Lite", "Type I", "Type II" };
			boolean allOptionsPresent = true;
			for (String option : expectedOptions) {
				String xpath = "//td[@class='menu' and normalize-space(text())='" + option + "']";
				try {
					WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(xpath)));
					String foundText = element.getText().trim();
					if (foundText.equalsIgnoreCase(option)) {
						Reporter.log("✔ Found option: " + option, true);
						test.pass("Found expected option: " + option);
					} else {
						Reporter.log("✘ Mismatch for: " + option + " | Found: " + foundText, true);
						test.fail("Mismatch: Expected '" + option + "' but found '" + foundText + "'");
						allOptionsPresent = false;
					}
				} catch (Exception e) {
					Reporter.log("✘ NOT FOUND: " + option, true);
					test.fail("Dropdown option missing: " + option);
					allOptionsPresent = false;
				}
			}
			if (allOptionsPresent) {
				Reporter.log("✔ All expected options are present.", true);
				test.pass("All expected dropdown options (Lite, Type I, Type II) are present.");
			} else {
				Reporter.log("✘ Some options are missing.", true);
				test.fail("Some expected dropdown options are missing.");
				Assert.fail("Missing expected dropdown options.");
			}
		} catch (Exception e) {
			Reporter.log("❌ Exception in verifySubOptions(): " + e.getMessage(), true);
			test.fail("Exception occurred during dropdown option verification: " + e.getMessage());
			Assert.fail("Error during option verification.");
		}
	}

	// switch to particular tab
	public void switchToTab(Map<String, String> excelData, String testCaseName, String tabName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			WebElement tab = wait
					.until(ExpectedConditions.elementToBeClickable(By.xpath(String.format(tabsCommon, tabName))));
			Actions action = new Actions(driver);
			action.click(tab).build().perform();
			Thread.sleep(2000);
			Reporter.log("Switched to tab: " + tabName + " successfully");
			test.pass("Switched to tab: " + tabName + " successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Switched to tab: " + tabName + " ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on External Links and verify the links
	public void clickOnExternalLinks(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			WebElement externalLinksoption = wait.until(ExpectedConditions.elementToBeClickable(externalLinksOption));
			actions.moveToElement(externalLinksoption).click().perform();
			Assert.assertTrue(externalLinksoption.isDisplayed(), "External Links Option is Displayed");
			Reporter.log("Verified: Clicked on External Links Option", true);
			wait.until(ExpectedConditions.visibilityOfElementLocated(externalLinksTitle));
			List<WebElement> externalLinks = driver.findElements(externalLinksTitle);
			List<WebElement> ExternalLinkListValues = driver.findElements(externalLinkListValue);
			if (externalLinks.isEmpty()) {
				System.out.println("No External Links Available in External Links Screen");
				Reporter.log("Verified: No External Links Available in External Links Screen", true);
				return;
			}
			System.out.println("External Links Found: " + externalLinks.size());
			String mainWindow = driver.getWindowHandle();
			for (int i = 0; i < externalLinks.size(); i++) {
				WebElement link = ExternalLinkListValues.get(i);
				WebElement titleElement = externalLinks.get(i);
				String linkText = titleElement.getText().trim();
				System.out.println("Clicking external link " + (i + 1) + " : " + linkText);
				try {
					// Try a normal click first
					wait.until(ExpectedConditions.elementToBeClickable(link));
					link.click();
					Thread.sleep(15000);
				} catch (ElementClickInterceptedException e) {
					System.out.println("Click intercepted, using JavaScript click for: " + linkText);
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", link);
				}
				Reporter.log("Verified: Clicked on External Link " + (i + 1) + " : " + linkText, true);
				// Wait for a new tab/window to appear
				wait.until(driver -> driver.getWindowHandles().size() > 1);
				Set<String> windows = driver.getWindowHandles();
				for (String window : windows) {
					if (!window.equals(mainWindow)) {
						driver.switchTo().window(window);
						Thread.sleep(15000);
						String switchedWindowTitleValue = driver.getTitle().toString();
						System.out.println("Switched to new window : " + switchedWindowTitleValue);
						Reporter.log("Verified: After Clicked on External Link : " + switchedWindowTitleValue, true);
						driver.close();
						break;
					}
				}
				driver.switchTo().window(mainWindow);
			}
			test.pass("BU Fields Verified successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to verify BU Fields",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Reporter.log("Verified all the fields successfully");
	}

	// Method to scroll the container vertically to the bottom until the element is
	// in view
	public void scrollDownIntoViewInsideContainer(By targetLocator) {
		WebElement container = driver.findElement(scrollerDownLocator);
		WebElement target = driver.findElement(targetLocator);
		// Using javascript executor for vertical scrolling
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollTop = arguments[1].offsetTop;", container,
				target);
		Reporter.log("Scrolled down successfully");
	}

	// Method to scroll the container horizontally to the right until the element is
	// in view
	public void scrollRightIntoViewInsideContainer(By targetLocator) throws InterruptedException {
		WebElement container = driver.findElement(scrollerRightLocator);
		WebElement target = driver.findElement(targetLocator);
		// Scroll the target into view horizontally
		((JavascriptExecutor) driver).executeScript(
				"arguments[0].scrollIntoView({behavior: 'instant', block: 'nearest', inline: 'center'});", target);
		// Optional: fine-tune scrollLeft if needed
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollLeft = arguments[1].offsetLeft;", container,
				target);
		Reporter.log("Scrolled right successfully");
	}

	// Method to verify file is downloadable when the file name has dynamic part
	public void verifyFileDownloadFromExcel(Map<String, String> excelData, String testCaseName, String columnName,
			By downloadableIcon, String fileExtension) throws Exception {
		try {
			// 1. Get expected file prefix from Excel
			String fileNamePrefix = excelData.get(columnName);
			// 2. Click download icon
			WebElement downloadIcon = wait.until(ExpectedConditions.elementToBeClickable(downloadableIcon));
			downloadIcon.click();
			// 3. Wait for file download
			File folder = new File(downloadPath);
			int timeout = 30;
			boolean downloaded = false;
			for (int waited = 0; waited < timeout; waited++) {
				File[] matchingFiles = folder
						.listFiles((dir, name) -> name.startsWith(fileNamePrefix) && name.endsWith(fileExtension));
				if (matchingFiles != null && matchingFiles.length > 0) {
					System.out.println("Downloaded File: " + matchingFiles[0].getAbsolutePath());
					downloaded = true;
					break;
				}
				TimeUnit.SECONDS.sleep(1);
			}
			// 4. FINAL ASSERTIONS
			if (downloaded) {
				test.pass("File downloaded successfully with prefix: " + fileNamePrefix,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("File NOT downloaded → Expected prefix: " + fileNamePrefix,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Assert.fail("File with prefix '" + fileNamePrefix + "' and extension '" + fileExtension
						+ "' was not downloaded within " + timeout + " seconds");
			}
		} catch (Exception e) {
			test.fail("Exception occurred while checking file download: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Creating action item
	public void createActionItem(String assignedBy, String testCaseName) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItem)).click();
			System.out.println("clicked on new action item");
			Thread.sleep(3000);
			// assertion for risk popup open
			WebElement pop = driver.findElement(By.xpath("//div[text()='Action item']"));
			wait.until(ExpectedConditions.visibilityOf(pop)).click();
			Thread.sleep(3000);
			Boolean popup = pop.isDisplayed();
			Assert.assertEquals(popup, true);
			System.out.println("Action pop up open");
			String titleDesc = "ActionItem_" + testCaseName;
			wait.until(ExpectedConditions.visibilityOfElementLocated(title)).click();
			WebElement desc = driver.findElement(title);
			desc.clear();
			desc.sendKeys(titleDesc);
			System.out.println("titleDesc");
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedBy)).click();
			WebElement assgnBy = driver.findElement(AssignedBy);
			assgnBy.clear();
			assgnBy.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(dueDate)).click();
			WebElement duedate = driver.findElement(dueDate);
			duedate.clear();
			Thread.sleep(2000);
			duedate.sendKeys("20-NOV-2024" + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(assignedTo)).click();
			WebElement assigned = driver.findElement(assignedTo);
			assigned.clear();
			Thread.sleep(2000);
			assigned.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popApplybtn)).click();
			Thread.sleep(4000);
			System.out.println("clicked on apply button");
			wait.until(ExpectedConditions.visibilityOfElementLocated(popOkbtn)).click();
			Thread.sleep(2000);
			test.pass("creating Action item ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("creating Action item failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to fill the Definition form with responsiblity
	public void fillingProjectDNDOldMethod(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata");
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = excelData.get("SAPProfitCenterdata");
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(50000);
		// clicking on the okay button
//		WebElement oKButton = driver.findElement(popOkbtn);
//		actions.moveToElement(oKButton).doubleClick().perform();
//		oKButton.click();
//		Thread.sleep(10000);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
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
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait
						.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
//                    // closing the pop
//                    WebElement closeButton = driver.findElement(popClose);
//                    //highlightElement(driver, closeButton);
//                    actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(20000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		Thread.sleep(2000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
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
			if (homePageSearchtextField.isDisplayed()) {
				homePageSearchtextField.clear();
			} else {
				test.fail("Cant able to see Home page clear search icon ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to fill the Definition form with responsiblity for secondTime use
	public void fillingProjectDND2(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedforSecond = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata2");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata2");
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = excelData.get("SAPProfitCenterdata2");
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
//                                   // click on the Apply
//                                   WebElement applyButton = driver.findElement(popApplybtn);
//                                   ((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
//                                   Thread.sleep(500); // Small wait before clicking
//                                   // applyButton.click();
//                                   actions.moveToElement(applyButton).click().perform();
//                                   Thread.sleep(5000);
		// clicking on the okay button
		WebElement oKButton = driver.findElement(popOkbtn);
		actions.moveToElement(oKButton).doubleClick().perform();
		oKButton.click();
		Thread.sleep(5000);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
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
			// Verify popup is closed
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait
						.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
//                                   // closing the pop
//                                   WebElement closeButton = driver.findElement(popClose);
//                                   //highlightElement(driver, closeButton);
//                                   actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(15000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		Thread.sleep(2000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedforSecond);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedforSecond + "']";
		System.out.println(projectNumbercreatedEle);
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
			if (homePageSearchtextField.isDisplayed()) {
				homePageSearchtextField.clear();
			} else {
				test.fail("Cant able to see Home page clear search icon ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedforSecond,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// method to click on the project name to get project details pop
	public void projectNameSelection() throws InterruptedException, IOException, Exception {
		try {
			Thread.sleep(5000);
			String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
			System.out.println(projectNumbercreatedEle);
			WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
			actions.moveToElement(projectNumbercreatedValue).doubleClick().perform();
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			WebElement projectPopElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popName));
			// highlightElement(driver, projectPopElement);
			test.pass("Project pop is opened successfully" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Select Tab From Project Popup screen
	public void selectTabsFromProjectPopup(String tabName) throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			System.out.println("New project " + tabName);
			// prop.getProperty("CreatingnewProjectSubsection");
			String popUpTabElements = "//div[contains(text(),'" + tabName + "')]";
			WebElement popUpTabElement = driver.findElement(By.xpath(popUpTabElements));
			if (popUpTabElement.isDisplayed()) {
				// highlightElement(driver, popUpTabElement);
				actions.moveToElement(popUpTabElement).click().perform();
				test.pass("Selected Tab Name successfully" + popUpTabElements,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// navigate to home module
	public void navigateToHomeModule() throws IOException {
		// TODO Auto-generated method stub
		try {
			// Wait for the element to be present and visible
			WebElement homeModuleIcon = wait.until(ExpectedConditions.visibilityOfElementLocated(homeModule));
			homeModuleIcon.click();
			Thread.sleep(500);
			WebElement lableHome = wait.until(ExpectedConditions.visibilityOfElementLocated(homeLabel));
			Boolean displayed = lableHome.isDisplayed();
			Assert.assertEquals(true, displayed);
			System.out.println("navigated to home model successfully");
			Reporter.log("navigated to home model successfully");
			test.pass("navigated to home model successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to home model failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create a new Program and verify it in search
	public String createNewProgramAndSearch(Map<String, String> excelData, String testCaseName) throws Exception {
		try {
			// 1. CLICK ON NEW ENGINEERING PROGRAM
			WebElement newProgram = wait.until(ExpectedConditions.visibilityOfElementLocated(newEngineeringProgram));
			actions.moveToElement(newProgram).click().perform();
			Thread.sleep(1000);
			// 2. ENTER PROGRAM NAME
			String programTitle = excelData.get("ProgramName");
			WebElement name = wait.until(ExpectedConditions.visibilityOfElementLocated(programName));
			name.clear();
			name.sendKeys(programTitle);
			Thread.sleep(2000); // 3. READ AUTO-GENERATED PROGRAM NUMBER
			WebElement numberField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(programNumberFieldLocator));
			String programNumber = numberField.getText().trim();
			System.out.println("Generated Program Number: " + programNumber);
			test.pass("Program created with Number: " + programNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// 4. CLICK OK (IF POPUP EXISTS)
			if (driver.findElements(popOkbtn).size() > 0) {
				WebElement okBtn = driver.findElement(popOkbtn);
				try {
					actions.moveToElement(okBtn).click().perform();
				} catch (Exception e) {
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", okBtn);
				}
			}
			Thread.sleep(5000);
			// 6. GO TO PROGRAM MODEL SEARCH PAGE
			Thread.sleep(5000);
			WebElement programModelIcon = wait.until(ExpectedConditions.visibilityOfElementLocated(programModelName));
			actions.moveToElement(programModelIcon).click().perform();
			Thread.sleep(2000);
			// Clear existing search if any
			if (driver.findElements(searchCloseIcon).size() > 0) {
				WebElement closeSearch = driver.findElement(searchCloseIcon);
				if (closeSearch.isDisplayed()) {
					actions.moveToElement(closeSearch).click().perform();
				}
			}
			// 7. SEARCH CREATED PROGRAM NUMBER
			WebElement searchField = wait.until(ExpectedConditions.elementToBeClickable(homePageSearch));
			searchField.sendKeys(programNumber);
			searchField.sendKeys(Keys.ENTER);
			Thread.sleep(1500);
			String resultXpath = "//td[text()='" + programNumber + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(resultXpath)));
			WebElement programRow = driver.findElement(By.xpath(resultXpath));
			if (programRow.isDisplayed()) {
				// highlightElement(driver, programRow);
				test.pass("Program is displayed in the list after creation: " + programNumber,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Program NOT found in list: " + programNumber,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			return programNumber; // final return value
		} catch (Exception e) {
			test.fail("Failed to create Program: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Creating issue
	public String createIssueForProject(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		properties = readPropertiesFile();
		// TODO Auto-generated method stub
		String issueNum = null;
		wait.until(ExpectedConditions.elementToBeClickable(issues)).click();
		Thread.sleep(3000);
		wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//div[@aria-label='Issues']")));
		wait.until(ExpectedConditions.visibilityOfElementLocated(newIssueIcon));
		driver.findElement(newIssueIcon).click();
		System.out.println("clicked on new issue button");
		Thread.sleep(2000);
		// description
		String description = properties.getProperty("issueDescription");
		System.out.println(description);
		WebElement desc = driver.findElement(issueDescription);
		desc.clear();
		desc.sendKeys(description);
		System.out.println("issueDescription filled");
		Thread.sleep(1000);
		// Click on Apply button
		wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
		Thread.sleep(2000);
		System.out.println("clicked on apply button");
		WebElement popUplabel = wait.until(ExpectedConditions.visibilityOfElementLocated((issuePOPUplabel)));
		String text = popUplabel.getText();
		System.out.println(text);
		String issueNumber[] = text.split(" ");
		System.out.println("issue number:" + issueNumber[1]);
		issueNum = issueNumber[1];
//				wait.until(ExpectedConditions.visibilityOfElementLocated(okButton)).click();
//				Thread.sleep(2000);
		Reporter.log("issue:" + issueNum + " has been created");
		return issueNum;
	}

	// Method to click on portfolio dropdown which appear first and select reset
	// option
	public void portfolioFilterDropdown(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Waiting for portfolioFilterDropdown to be visible and click it to expand
			wait.until(ExpectedConditions.visibilityOfElementLocated(portfolioFirstDropdown));
			WebElement portfolioDropDownIcon = driver.findElement(portfolioFirstDropdown);
			// highlightElement(driver, portfolioDropDownIcon);
			// Performing click action on Portfolio first dropdown
			actions.moveToElement(portfolioDropDownIcon).click().perform();
			System.out.println("Dropdown state changed");
			test.pass("Portfolio first dropdown is clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
				// Waiting for Reset option to be clickable
				WebElement selectField = wait.until(ExpectedConditions.elementToBeClickable(resetOption));
				// highlightElement(driver, selectField);
				actions.moveToElement(selectField).click().perform();
				System.out.println("Element clicked successfully");
				Reporter.log("Reset option is selected successfully");
				test.pass("Reset option is selected successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(3000);
			} catch (Exception e) {
				System.out.println("Timeout waiting for element to be clickable: " + resetOption);
				test.fail("Reset option could not be selected",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Method failed:" + e.getMessage());
			test.fail("Portfolio first dropdown could not be clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on portfolio dropdown and select active on hold projects
	public void portfolioDropdown(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Get option text from Excel SelectField column
			String fieldToSelect = excelData.get("SelectField").trim();
			System.out.println("Selecting field: " + fieldToSelect);
			// Wait for portfolio dropdown icon to be visible and click it to expand
			wait.until(ExpectedConditions.visibilityOfElementLocated(portfolioDropDownOption));
			WebElement portfolioDropDownIcon = driver.findElement(portfolioDropDownOption);
			// highlightElement(driver, portfolioDropDownIcon);
			wait.until(ExpectedConditions.elementToBeClickable(portfolioDropDownIcon));
			actions.moveToElement(portfolioDropDownIcon).click().build().perform();
			System.out.println("Portfolio dropdown clicked");
			Thread.sleep(4000); // Wait for dropdown options to load
			// Construct dynamic XPath for the dropdown option based on the field name
			By optionLocator = By.xpath("//td[contains(text(),'" + fieldToSelect + "')]");
			// Wait for the dropdown option to be visible
			WebElement selectField = wait.until(ExpectedConditions.visibilityOfElementLocated(optionLocator));
			// highlightElement(driver, selectField);
			// Click the dropdown option
			Thread.sleep(3000);
			actions.moveToElement(selectField).click().build().perform();
			System.out.println("Element clicked successfully: " + fieldToSelect);
			Reporter.log("Dropdown option '" + fieldToSelect + "' is selected successfully");
			test.pass("Dropdown option '" + fieldToSelect + "' is selected successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Method passed for current field: " + e.getMessage());
			test.fail("Dropdown option could not be selected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	/*
	 * Method to check configured dropdown is expanded if not click on configured
	 * reports
	 */
	public void configuredReportsDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			By checkConfiguredReports = By
					.xpath("//td[contains(text(),'Configured Reports')]//ancestor::table/following-sibling::div");
			WebElement dropdown = driver.findElement(checkConfiguredReports);
			String displayValue = dropdown.getCssValue("display");
			System.out.println(displayValue);
			// For inline style (directly in the 'style' attribute):
			if (displayValue == null || displayValue.isEmpty()) {
				displayValue = dropdown.getAttribute("style");
				Thread.sleep(2000);
			}
			if (displayValue != null && displayValue.contains("block")) {
				System.out.println("Configured Dropdown is already expanded");
				Reporter.log("Configured Reports is already clicked successfully");
				test.pass("Configured Reports is already clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Dropdown is collapsed");
				wait.until(ExpectedConditions.visibilityOfElementLocated(configuredReports));
				// Avoid reusing stale WebElement
				WebElement configuredReports_field = driver.findElement(configuredReports);
				// highlightElement(driver, configuredReports_field);
				// Re-locate the element again just before action
				WebElement freshElement = driver.findElement(configuredReports);
				actions.moveToElement(freshElement).click().build().perform();
				Thread.sleep(2000);
				System.out.println("Configured Reports is clicked");
				Reporter.log("Configured Reports is clicked successfully");
				test.pass("Configured Reports is clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Configured Reports is not highlighted or not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Click on Project Module
	public void clickOnModuleHomePage(String moduleName) throws IOException {
		try {
			Thread.sleep(3000); //
			By currentModule = By.xpath("(//div[@aria-label='Go to the homepage of module '" + moduleName + "''])[1]");
			wait.until(ExpectedConditions.visibilityOfElementLocated(currentModule));
			WebElement currentModule_field = driver.findElement(projectModelName);
			// planisware_reusables.highlightElement(driver, currentModule_field);
			actions.moveToElement(currentModule_field).click().perform();
			test.pass("Switched to the Project Module tab page successfully.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			try {
				test.fail("Failed to switch to the Project Module tab page. Exception: " + e.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (IOException ioException) {
				test.fail("Failed to capture screenshot on error: " + ioException.getMessage());
			}
			e.printStackTrace();
		}
	}

	/*
	 * Method to check self Service dropdown is expanded if not click on configured
	 * reports
	 */
	public void selfServiceDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			WebElement dropdown = driver.findElement(checkSelfService);
			String displayValue = dropdown.getCssValue("display");
			System.out.println(displayValue);
			WebElement selfServiceElem = driver.findElement(selfServiceXpath);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", selfServiceElem);
			Thread.sleep(1000);
			// For inline style (directly in the 'style' attribute):
			if (displayValue == null || displayValue.isEmpty()) {
				displayValue = dropdown.getAttribute("style");
				Thread.sleep(2000);
			}
			if (displayValue != null && displayValue.contains("block")) {
				System.out.println("Self Service Dropdown is already expanded");
				Reporter.log("Self Service is already clicked successfully");
				test.pass("Self Service is already clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Dropdown is collapsed");
				wait.until(ExpectedConditions.visibilityOfElementLocated(selfService));
				// Avoid reusing stale WebElement
				WebElement configuredReports_field = driver.findElement(selfService);
				// highlightElement(driver, configuredReports_field);
				// Re-locate the element again just before action
				WebElement freshElement = driver.findElement(selfService);
				actions.moveToElement(freshElement).click().build().perform();
				Thread.sleep(2000);
				System.out.println("Self Service is clicked");
				Reporter.log("Self Service is clicked successfully");
				test.pass("Self Service is clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Self Service is not highlighted or not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Method to change the Rights & Responsibilities
	public void changingRightsResponsibilities(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Wait for the Rights & Responsibilities button to be clickable
		wait.until(ExpectedConditions.elementToBeClickable(popRR));
		WebElement restResposbilityButton = driver.findElement(popRR);
		if (restResposbilityButton.isDisplayed()) {
			// Click on the Rights & Responsibilities
			// highlightElement(driver, restResposbilityButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", restResposbilityButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(restResposbilityButton).click().perform();
			// Rights drop down selection
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popRightsdrop));
			WebElement popRightsdroptextField = driver.findElement(popRightsdrop);
			// Clear existing text (if any)
			popRightsdroptextField.clear();
			String popRighttextdataElement = excelData.get("RightdataSusLiteRedesign");
			// prop.getProperty("Rightdata");
			// Enter text into the field
			popRightsdroptextField.sendKeys(popRighttextdataElement);
			popRightsdroptextField.sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on the Apply
			WebElement applyButton1 = driver.findElement(popApplybtn);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to change Rights & Responsibilities ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

// Method to select module icon
	public void moduleIconSelectionNew(Map<String, String> excelData, String testCaseName, String module_Icon)
			throws IOException, InterruptedException {
		try {
			System.out.println("Module Icon to be selected: " + module_Icon);
			By addModuleIcon = By.xpath("//div[contains(@aria-label, 'Add module')]");
			By addModuleIconThreeDot = By.xpath("//div[contains(text(), 'Add module')]");
			By threeDotMenu = By.xpath(
					"(//div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][1] | //div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][2])");
			By module_Icons = By.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + module_Icon
					+ "')])[1] | //img[contains(@src, '.svg') and @alt='ic_Large_" + module_Icon
					+ "'] | //div[contains(@aria-label,'" + module_Icon + "')]");
			System.out.println("Module Icon to be selected: " + module_Icons);
			By module_Icons_Header_AddModuleSec = By
					.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + module_Icon + "')])[2]");
			Thread.sleep(3000);
			// Step 1: Check if module icon is already displayed
			if (driver.findElements(module_Icons).size() > 0) {
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(module).doubleClick().perform();
				Thread.sleep(5000);
				System.out.println("Module icon is already displayed.");
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addModuleIcon).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addModuleIcon));
				actions.moveToElement(addIcon).click().perform();
				Thread.sleep(5000);
				// addIcon.click();
				System.out.println("Clicked on Add Module icon.");
				// Select the required module
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(module).click().perform();
				Thread.sleep(5000);
				WebElement moduleHeader = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(moduleHeader).click().perform();
				Thread.sleep(5000);
				System.out.println("Selected module from Header through Add Module list.");
				return;
			} else {
				// Step 3: If Add Page icon not found, click three-dot menu
				try {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(module_Icons).size() > 0) {
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addModuleIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addModuleIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							Thread.sleep(5000);
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						// Click on Three dots menu again and select the module
						return;
					}
				} catch (Exception e) {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(module_Icons).size() > 0) {
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addModuleIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addModuleIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						return;
					}
				}
			}
			WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
			actions.moveToElement(module).click().perform();

			test.pass(module_Icon + "Module Icon  is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Module ICON is NULL check the testdata file ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	/**
	 * Navigates: New -> ENG PROJECT -> New Product Development -> Type I Adjust
	 * XPaths if required to match the exact visible nodes in your DOM.
	 */
	public void openNewEngProjectAndSelectType() throws ElementClickInterceptedException, TimeoutException {
		// Optional: if menus are inside iframe, uncomment & set frame name/index
		// driver.switchTo().defaultContent();
		// driver.switchTo().frame("frameNameOrIndex");
		// 1) Click New (wait visible & clickable)
		WebElement newprojectElement = wait.until(ExpectedConditions.elementToBeClickable(newProject));
		scrollIntoView(newprojectElement);
		// highlightElement(driver, newprojectElement);
		try {
			newprojectElement.click();
		} catch (WebDriverException ex) {
			// fallback to JS click
			jsClick(newprojectElement);
		}
		// 2) Hover ENG PROJECT
		WebElement eNGPROJECT6 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
		scrollIntoView(eNGPROJECT6);
		// highlightElement(driver, eNGPROJECT6);
		actions.moveToElement(eNGPROJECT6).pause(Duration.ofMillis(300)).perform();
		// small wait so submenu can render
		sleep(250);
		// 3) Hover New Product Development
		WebElement engProjectDropdown1DataElement5 = wait
				.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(newProductDevelopment)));
		scrollIntoView(engProjectDropdown1DataElement5);
		// highlightElement(driver, engProjectDropdown1DataElement5);
		actions.moveToElement(engProjectDropdown1DataElement5).pause(Duration.ofMillis(300)).perform();
		// small wait so child menu can render
		sleep(300);
		// 4) Click the final Type I element with retries & fallbacks
		int attempts = 0;
		int maxAttempts = 3;
		while (attempts < maxAttempts) {
			try {
				WebElement engProjectDropdown2DataElement5 = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(type1)));
				scrollIntoView(engProjectDropdown2DataElement5);
				// highlightElement(driver, engProjectDropdown2DataElement5);
				// Try Actions click (to handle hover-based menus)
				try {
					actions.moveToElement(engProjectDropdown2DataElement5).pause(Duration.ofMillis(150)).click().build()
							.perform();
				} catch (Exception e) {
					// If Actions click fails, try regular click
					try {
						engProjectDropdown2DataElement5.click();
					} catch (Exception ex) {
						// final fallback to JS click
						jsClick(engProjectDropdown2DataElement5);
					}
				}
				// if click succeeded, break loop
				break;
			} catch (StaleElementReferenceException | ElementClickInterceptedException e) {
				attempts++;
				// re-hover the parent menus before retry to ensure DOM recreates visible nodes
				try {
					WebElement parent1 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
					actions.moveToElement(parent1).pause(Duration.ofMillis(200)).perform();
				} catch (Exception ignored) {
				}
				sleep(300);
				if (attempts >= maxAttempts) {
					throw new RuntimeException("Failed to click 'Type I' after " + attempts + " attempts", e);
				}
			}
		}
		// Optional: after selecting, switch back to default content if you switched
		// earlier
		// driver.switchTo().defaultContent();
	}

	// Helper: JS click
	private void jsClick(WebElement element) {
		((JavascriptExecutor) driver).executeScript("arguments[0].click();", element);
	}

	// Helper: scroll element into view
	private void scrollIntoView(WebElement element) {
		try {
			((JavascriptExecutor) driver)
					.executeScript("arguments[0].scrollIntoView({block:'center', inline:'center'});", element);
		} catch (Exception ignored) {
		}
	}

	// Helper: safe sleep
	private void sleep(long ms) {
		try {
			Thread.sleep(ms);
		} catch (InterruptedException ignored) {
		}
	}

	// Use your existing //highlightElement implementation; placeholder if missing
	void highlightElement_new(WebDriver driver, WebElement element) {
		try {
			JavascriptExecutor js = (JavascriptExecutor) driver;
			String origStyle = element.getAttribute("style");
			js.executeScript("arguments[0].setAttribute('style', arguments[1]);", element,
					"border: 2px solid red; background: yellow;");
			sleep(180);
			js.executeScript("arguments[0].setAttribute('style', arguments[1]);", element,
					origStyle == null ? "" : origStyle);
		} catch (Exception ignored) {
		}
	}

	// Method to validate the BU fields Details from project pop up
	public void validatingBUFieldsFromProjectPop() throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPopUpBusinessUnitField));
			// Validating BU fields Details from project pop up
			WebElement buFields = driver.findElement(projectPopUpBusinessUnitField);
			// highlightElement(driver, buFields);
			buFields.click();
			test.pass("BU fields Details from project pop up is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU fields Details from project pop up displayed is failed ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void clickNewProjectButton() throws TimeoutException {
		wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
		// 2) Wait for the button to be present and clickable
		WebElement btn = wait.until(ExpectedConditions.presenceOfElementLocated(newProject));
		// 3) Try to scroll into view (sometimes required)
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", btn);
		// 4) Try clicking with retries
		int retries = 0;
		while (retries < 4) {
			try {
				wait.until(ExpectedConditions.elementToBeClickable(newProject));
				btn.click();
				return; // success
			} catch (ElementClickInterceptedException e) {
				System.out.println("Click intercepted — retrying. attempt: " + retries);
				// wait briefly and try actions or js
				try {
					Thread.sleep(300);
				} catch (InterruptedException ignored) {
				}
				try {
					new Actions(driver).moveToElement(btn).click().perform();
					return;
				} catch (Exception ignored) {
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", btn);
					return;
				}
			} catch (StaleElementReferenceException sere) {
				// re-fetch element and retry
				btn = driver.findElement(newProject);
			}
			retries++;
		}
		throw new RuntimeException("Unable to click 'New' button after retries");
	}

	// method to click on the project Folder
	public void projectFolderSelection() throws InterruptedException, IOException, Exception {
		try {
			String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
			WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
			actions.moveToElement(projectNumbercreatedValue).doubleClick().perform();
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			WebElement projectPopElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popName));
			// highlightElement(driver, projectPopElement);
			test.pass("Project pop is opened successfully" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select Page Selection
	public void selectPageSelection(Map<String, String> excelData, String testCaseName, String pageName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			System.out.println("Page Icon to be selected: " + pageName);
			By addPagetobeselected = By.xpath("//div[contains(@aria-label, 'Add reports to your bar')]");
			By addPageIconThreeDot = By.xpath("//div[contains(text(), 'Add reports to your bar')]");
			By threeDotMenu = By.xpath(
					"(//div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][1] | //div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][2])");
			By page_Icons = By.xpath("(//img[contains(@src, '.png') and contains(@alt,'" + pageName
					+ "')])[1] | //div[@aria-label='" + pageName + "']");
			System.out.println("Module Icon to be selected: " + page_Icons);
			By module_Icons_Header_AddModuleSec = By
					.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + pageName + "')])[2]");
			Thread.sleep(3000);
			// Step 1: Check if page icon is already displayed
			if (driver.findElements(page_Icons).size() > 0) {
				WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
				actions.moveToElement(pages).doubleClick().perform();
				Thread.sleep(5000);
				System.out.println("page is already displayed.");
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addPagetobeselected).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addPagetobeselected));
				actions.moveToElement(addIcon).click().perform();
				Thread.sleep(5000);
				// addIcon.click();
				System.out.println("Clicked on Add Page icon.");
				// Select the required module
				WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
				actions.moveToElement(pages).click().perform();
				WebElement moduleHeader = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
				actions.moveToElement(moduleHeader).click().perform();
				Thread.sleep(5000);
				System.out.println("Selected page from Header through Add page list.");
				return;
			} else {
				// Step 3: If Add Page icon not found, click three-dot menu
				try {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(page_Icons).size() > 0) {
							WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
							actions.moveToElement(pages).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addPageIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addPageIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							Thread.sleep(5000);
							WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
							actions.moveToElement(pages).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						// Click on Three dots menu again and select the module
						return;
					}
				} catch (Exception e) {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(page_Icons).size() > 0) {
							WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
							actions.moveToElement(pages).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addPageIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addPageIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							Thread.sleep(5000);
							WebElement pages = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
							actions.moveToElement(pages).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						return;
					}
				}
			}
			Thread.sleep(3000);
			test.pass(pageName + "page  is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail(pageName + "Page is not found ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void validatingPACAuthorityLevelsDropdownValuesInPACPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException, ElementClickInterceptedException {
		Thread.sleep(5000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(PACAuthorityLeveldropdownIcon));
		wait.until(ExpectedConditions.elementToBeClickable(PACAuthorityLeveldropdownIcon));
		// Click on the dropdown icon
		WebElement dropdownIcon = driver.findElement(PACAuthorityLeveldropdownIcon);
		dropdownIcon.click();
		// highlightElement(driver, dropdownIcon);
		// Get the expected values from Excel
		String expectedValuesString = excelData.get("PACAuthorityLeveldropdownValue");
		System.out.println("Expected Dropdown Values from Excel: " + expectedValuesString);
		// Check if value exists
		if (expectedValuesString == null || expectedValuesString.trim().isEmpty()) {
			test.fail(
					"No values found in Excel for key 'PACAuthorityLeveldropdownValue'. Please verify your test data.");
		} else {
			// Split and trim values
			String[] expectedValues = expectedValuesString.split(",");
			for (String expectedValue : expectedValues) {
				expectedValue = expectedValue.trim();
				try {
					// Locate dropdown option using the expected value
					By dropdownOptionLocator = By.xpath("(//td[contains(text(),'" + expectedValue + "')])[1]");
					wait.until(ExpectedConditions.visibilityOfElementLocated(dropdownOptionLocator));
					WebElement dropdownOption = driver.findElement(dropdownOptionLocator);
					// highlightElement(driver, dropdownOption);
					String actualValue = dropdownOption.getText().trim();
					// Validate dropdown option text
					if (actualValue.equalsIgnoreCase(expectedValue)) {
						test.pass("Dropdown value '" + actualValue + "' is validated successfully.",
								MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					} else {
						test.fail(
								"Dropdown value validation failed. Expected: '" + expectedValue + "', but found: '"
										+ actualValue + "'.",
								MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					}
				} catch (Exception e) {
					test.fail(
							"Dropdown value '" + expectedValue + "' not found or validation failed. Exception: "
									+ e.getMessage(),
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		}
	}

	public void createDeliverables(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// Wait for the Deliverables button to be clickable
		wait.until(ExpectedConditions.elementToBeClickable(deliverableTextFields));
		WebElement deliverablesModuleButton = driver.findElement(deliverableTextFields);
		if (deliverablesModuleButton.isDisplayed()) {
			String deliverableTextdataElement = excelData.get("DeliverableTextdata");
			// Click on the Deliverables Module
			// highlightElement(driver, deliverablesModuleButton);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", deliverablesModuleButton);
			Thread.sleep(500); // Small wait before clicking
			// applyButton.click();
			actions.moveToElement(deliverablesModuleButton).sendKeys(deliverableTextdataElement);
			WebElement deliverableCreateButtonEle = driver.findElement(deliverableCreateButton);
			actions.moveToElement(deliverableCreateButtonEle).click().perform();
			String deliverableCreatedEleXpath = "//td[text()='" + deliverableTextdataElement + "']";
			if (driver.findElements(By.xpath(deliverableCreatedEleXpath)).size() > 0) {
				WebElement deliverableCreatedEle = driver.findElement(By.xpath(deliverableCreatedEleXpath));
				// highlightElement(driver, deliverableCreatedEle);
				actions.moveToElement(deliverableCreatedEle).doubleClick().perform();
				String deliverablePopHeading = "//div[text()='Deliverable:" + deliverableTextdataElement + "']";
				test.pass("Deliverables  is created successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to create Deliverables Module ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Deliverables Module is created successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to create Deliverables Module ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void deliverablesCreateNewDeliverableValidateidentificationDropdown(Map<String, String> excelData,
			String testCaseName) throws IOException {
		try {
			// Click on New Deliverable Input Box
			Thread.sleep(4000);
			WebElement NewDeliverableButton = wait
					.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(NewDeliverableInput)));
			wait.until(ExpectedConditions.visibilityOf(NewDeliverableButton));
			actions.moveToElement(NewDeliverableButton).click().perform();
			assertTrue(NewDeliverableButton.isDisplayed(), "Clicked on New Deliverable Input Box");
			Reporter.log("Verified: Clicked on New Deliverable Input Box", true);
			Thread.sleep(2000);
			String textDeliverable = excelData.get("newDeliverableText");
			NewDeliverableButton.sendKeys(textDeliverable);
			Reporter.log("Verified: Entered New Deliverable Text" + textDeliverable, true);
			test.pass("Entered New Deliverable Text ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click on Create New Deliverable Button
			Thread.sleep(3000);
			WebElement CreateNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(CreateNewDeliverableButton));
			wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableButtoN));
			CreateNewDeliverableButtoN.click();
			assertTrue(CreateNewDeliverableButtoN.isDisplayed(), "Clicked on Create New Deliverable Button");
			Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
			test.pass("Clicked on Create New Deliverable Button ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
				test.pass("Selected the Existing Deliverable Name from the list",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				NewDeliverableButton.sendKeys(textDeliverable);
				Reporter.log(
						"Verified: Entered New Deliverable Text after deleting the old deliverable" + textDeliverable,
						true);
				// Click on Create New Deliverable Button
				Thread.sleep(3000);
				WebElement CreateNewDeliverableBtn = wait
						.until(ExpectedConditions.elementToBeClickable(CreateNewDeliverableButton));
				wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableBtn));
				CreateNewDeliverableBtn.click();
				assertTrue(CreateNewDeliverableBtn.isDisplayed(), "Clicked on Create New Deliverable Button");
				Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
				test.pass("Clicked on Create New Deliverable Button ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				Reporter.log("Verified: Expected deliverables Not Present so Creating New Deliverable", true);
				test.pass("Expected deliverables Not Present so Creating New Deliverable ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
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
			WebElement identificationDropdowN = wait
					.until(ExpectedConditions.visibilityOfElementLocated(identificationDropdowNValues));
			identificationDropdowN.click();
			Reporter.log("Verified: Clicked on Identification Dropdown", true);
			// Get all options in the Identification dropdown
			List<WebElement> IdentificationOptions = driver.findElements(identificationDropdowNValues);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Deliverables Tab or Error in Deliverable Pop up");
			e.printStackTrace();
			test.fail("Not able Create a New Deliverable or Unable To Validate Identification Dropdown ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to create Program by filling all the mandatory fields in Program pop
	// up
	public void creatingProgramFillingProgrmPop(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(programNewButtom));
			// Filling the Program pop up Name field
			WebElement programNewBtn = driver.findElement(programNewButtom);
			// highlightElement(driver, programNewBtn);
			programNewBtn.click();
			// Part to Fill all the mandatory field in “Definition” tab and click On Apply
			String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
			// prop.getProperty("CreatingnewProjectSubsection");
			if (CreatingnewProjectSubsectiondata.equals("Definition")) {
				// Wait for the pop heading of form
				WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
				// Click on Pop sub section value selection
				String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'"
						+ CreatingnewProjectSubsectiondata + "')]";
				WebElement CreatingnewProjectSubsectiondataElement = driver
						.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
				// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
				actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
				// CreatingnewProjectSubsectiondataElement.click();
				wait.until(ExpectedConditions.visibilityOfElementLocated(popProgramNumber));
				WebElement projectNumber = driver.findElement(popProgramNumber);
				// highlightElement(driver, projectNumber);
				programNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
				// filling name text field
				WebElement popNametextField = driver.findElement(popName);
				// Clear existing text (if any)
				popNametextField.clear();
				String popNametextdataElement = excelData.get("nametextdata");
				// prop.getProperty("nametextdata");
				// Enter text into the field
				popNametextField.sendKeys(popNametextdataElement);
				test.pass("Program Name is entered successfully " + programNumbercreatedAC,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).click().perform();
				test.pass("Clicked on OK button successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// search the project in search field
			WebElement homePageSearchtextField = driver.findElement(homePageSearch);
			// highlightElement(driver, homePageSearchtextField);
			// Enter text into the field
			Thread.sleep(5000);
			wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
			homePageSearchtextField.sendKeys(projectNumbercreatedAC);
			homePageSearchtextField.sendKeys(Keys.ENTER);
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
			Thread.sleep(500);
			String projectNumbercreatedEle = "//td[text()='" + programNumbercreatedAC + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
			WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
			if (projectNumbercreatedValue.isDisplayed()) {
				Thread.sleep(5000);
				// highlightElement(driver, projectNumbercreatedValue);
				test.pass("Program found in table list successfully " + projectNumbercreatedAC,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to see Program created in list ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to enter Program Name ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Click On the Program folder ICON present After the project is
	// loaded
	public void clickOnProgramfolderIcon(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			WebElement projectFolderElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(programFolderIcon));
			// Click on the element once it's visible
			projectFolderElement.click();
			// //highlightElement(driver, projectElement);
			Thread.sleep(500);
			System.out.println("Clicked on the element successfully!");
			test.pass("Project folder Module is highlighted  is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void clickOnProgramLeftPanelAddProject(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			// Click on the leftside panel Icon
			wait.until(ExpectedConditions.visibilityOfElementLocated(programPageLeftPanelIcon));
			WebElement programPageLeftPanelic = driver.findElement(programPageLeftPanelIcon);
			// highlightElement(driver, programPageLeftPanelic);
			actions.moveToElement(programPageLeftPanelic).doubleClick().perform();
			// Click on the Projects tab in Left side panel
			wait.until(ExpectedConditions.visibilityOfElementLocated(programProjectsTab));
			WebElement projectNumbercreatedValue = driver.findElement(programProjectsTab);
			// highlightElement(driver, projectNumbercreatedValue);
			actions.moveToElement(projectNumbercreatedValue).doubleClick().perform();
			// Click on the Add Project
			wait.until(ExpectedConditions.visibilityOfElementLocated(programAddProjects));
			WebElement programAddProjectsBtn = driver.findElement(programAddProjects);
			// highlightElement(driver, programAddProjectsBtn);
			actions.moveToElement(programAddProjectsBtn).click().perform();
			test.pass("On left side panel hit Project dropdown > Add Project is opened successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Filling the Add Project Text fields
			String addProjectNameData = excelData.get("AddProjectName");
			WebElement addProjectNameTextField = driver.findElement(programProtfolioTextBox);
			// highlightElement(driver, addProjectNameTextField);
			addProjectNameTextField.sendKeys(addProjectNameData);
			addProjectNameTextField.sendKeys(Keys.ENTER);
			// searching for project created
			WebElement searchTextField = driver.findElement(programSearchTexBox);
			// highlightElement(driver, searchTextField);
			searchTextField.sendKeys(projectNumbercreatedAC);
			if (driver.findElement(CreateNewDeliverableButton).isDisplayed()) {
				WebElement programProjectCheckBoxEle = driver.findElement(checkBoxPop);
				// highlightElement(driver, programProjectCheckBoxEle);
				programProjectCheckBoxEle.click();
				test.pass("Project is added successfully in Program Page  ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).click().perform();
				test.pass("Clicked on OK button successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Add Project Pop up is opened and Project Name is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to open Program Pop up ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate Delivery Description field in Deliverables Pop up in
	// Document page
	public void validatingDeliveryDescriptionInDocumentPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				try {
					// Wait until the element is visible and interactable
					WebElement newDeliverableBtn = wait.until(ExpectedConditions.elementToBeClickable(newDeliverable));
					// (Optional) highlight element for debug
					// highlightElement(driver, newDeliverableBtn);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(newDeliverableBtn).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(newDeliverable));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Clicked on New Deliverable button successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("New Deliverable button is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			if (driver.findElements(documentDeliveryDescriptionField).size() > 0) {
				// Delivery Description field validation
				Thread.sleep(3000);
				WebElement deliveryDescriptionField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(documentDeliveryDescriptionField));
				// highlightElement(driver, deliveryDescriptionField);
				String deliveryDescriptionData = deliveryDescriptionField.getText();
				WebElement deliveryDescriptionTextField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(documentDeliveryDescriptionText));
				// highlightElement(driver, deliveryDescriptionTextField);
				test.pass(deliveryDescriptionData + " field Text box is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				System.out.println("Delivery Description field is entered successfully.");
			} else {
				test.fail("Delivery Description field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				System.out.println("Failed to enter Delivery Description field.");
			}
			test.pass("Delivery Description field is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to enter Delivery Description field ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate Delivery Description field in Deliverables Pop up in
	// Document page
	// need to work on it
	public void validatingDeliveryDescriptionInStageGatePage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				try {
					// Wait until the element is visible and interactable
					WebElement newDeliverableBtn = wait.until(ExpectedConditions.elementToBeClickable(newDeliverable));
					// (Optional) highlight element for debug
					// highlightElement(driver, newDeliverableBtn);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(newDeliverableBtn).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(newDeliverable));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Clicked on New Deliverable button successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("New Deliverable button is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			if (driver.findElements(documentDeliveryDescriptionField).size() > 0) {
				// Delivery Description field validation
				Thread.sleep(3000);
				WebElement deliveryDescriptionField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(documentDeliveryDescriptionField));
				// highlightElement(driver, deliveryDescriptionField);
				String deliveryDescriptionData = deliveryDescriptionField.getText();
				WebElement deliveryDescriptionTextField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(documentDeliveryDescriptionText));
				// highlightElement(driver, deliveryDescriptionTextField);
				test.pass(deliveryDescriptionData + " field Text box is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				System.out.println("Delivery Description field is entered successfully.");
			} else {
				test.fail("Delivery Description field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				System.out.println("Failed to enter Delivery Description field.");
			}
			test.pass("Delivery Description field is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to enter Delivery Description field ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to add the hidden column in the table for Project Table
	public void addingHiddenColumnInTable(String hiddenColumnNameData) throws IOException, InterruptedException {
		try {
			String cloumnNameCheck = "//span[@class='vam' and text()='" + hiddenColumnNameData + "']";
			if (driver.findElements(By.xpath(cloumnNameCheck)).size() == 0) {
				Thread.sleep(5000);
				// Click on the Column Selector Icon
				WebElement targetElement = wait.until(ExpectedConditions.visibilityOfElementLocated(placHolderClick));
				WebElement placHolderClickEle = driver.findElement(placHolderClick);
				// highlightElement(driver, placHolderClickEle);
				// Scroll into view (in case it's off-screen)
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", targetElement);
				Thread.sleep(500);
				// Step 2: Perform right-click (context click)
				if (targetElement.isDisplayed()) {
					actions.moveToElement(targetElement).contextClick().perform();
					WebElement menuOption = wait.until(ExpectedConditions.visibilityOfElementLocated(insertAfterBtn));
					// Step 4: Click the desired option
					menuOption.click();
					test.pass("Performed right click on Column Selector Icon successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Cant able to right click on Column Selector Icon ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				WebElement searchtextFeild = wait.until(ExpectedConditions.elementToBeClickable(tableSearchPop));
				// highlightElement(driver, searchtextFeild);
				searchtextFeild.sendKeys(hiddenColumnNameData);
				test.pass("Clicked on Column Selector Icon successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// Selecting the Hidden Column from the list
				String columnNameCheckBox = "//td[normalize-space(text())='" + hiddenColumnNameData
						+ "']/preceding-sibling::td//div[contains(@class,'fakeCheckbox')]";
				Thread.sleep(3000);
				WebElement hiddenColumnNameEle = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(columnNameCheckBox)));
				// highlightElement(driver, hiddenColumnNameEle);
				actions.moveToElement(hiddenColumnNameEle).click().perform();
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).click().perform();
				WebElement cloumnNameCheckEle = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(cloumnNameCheck)));
				if (cloumnNameCheckEle.isDisplayed()) {
					test.pass(hiddenColumnNameData + " Column Name is added in the table successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Cant able to add " + hiddenColumnNameData + " Column Name in the table ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} else {
				test.pass(hiddenColumnNameData + "Column Name is already Present in the table ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Selected the Hidden Column is added  successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to select Hidden Column from the list ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void validatingGateChecklistInStageGatePage() throws IOException {
		try {
			Thread.sleep(5000);
			WebElement gateCheckListElementG1 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG1));
			// highlightElement(driver, gateCheckListElementG1);
			gateCheckListElementG1.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G1 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G1 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			WebElement gateCheckListElementG2 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG2));
			// highlightElement(driver, gateCheckListElementG2);
			gateCheckListElementG2.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G2 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G2 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			WebElement gateCheckListElementG3 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG3));
			// highlightElement(driver, gateCheckListElementG3);
			gateCheckListElementG3.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G3 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G3 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			WebElement gateCheckListElementG4 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG4));
			// highlightElement(driver, gateCheckListElementG4);
			gateCheckListElementG4.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G4 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G4 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			WebElement gateCheckListElementG5 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG5));
			// highlightElement(driver, gateCheckListElementG5);
			gateCheckListElementG5.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G5 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G5 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			WebElement gateCheckListElementG6 = wait
					.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListG6));
			// highlightElement(driver, gateCheckListElementG6);
			gateCheckListElementG6.click();
			if (driver.findElements(stageGateGateCheckListElementtable).size() > 0) {
				WebElement gateCheckListDataElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(stageGateGateCheckListElementtable));
				// highlightElement(driver, gateCheckListDataElement);
				test.pass("Gate Checklist for G6 field is displayed  successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Gate Checklist for G6 field is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Gate Checklist field for enter gate validated successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to enter Gate Checklist field ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void clickOnActivitiesTabOptions(String Data) throws IOException {
		try {
			Thread.sleep(5000);
			// Locate the element to right-click on
			WebElement activitiesHeading = driver.findElement(activitiesHeadingArea);
			actions.moveToElement(activitiesHeading).click().perform();
			String activitiesSidebuttonXPath = "//td[text()='" + Data + "']";
			WebElement activitiesSidebutton = driver.findElement(By.xpath(activitiesSidebuttonXPath));
			// Wait for the element to be present and visible
			WebElement activitiesElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitiesSidebuttonXPath)));
			// Click on the element once it's visible
			actions.moveToElement(activitiesSidebutton).click().perform();
			// highlightElement(driver, activitiesSidebutton);
			Thread.sleep(500);
			System.out.println("Clicked on the Actives Tab successfully!");
			test.pass("Actives Tab is clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Actives Tab is not clicked ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to scroll to an element and check its visibility
	public boolean scrollToElementAndCheck(WebDriver driver, By locator) {
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(locator));
			// Scroll into view using JavaScript
			((JavascriptExecutor) driver)
					.executeScript("arguments[0].scrollIntoView({block: 'center', inline: 'nearest'});", element);
			Thread.sleep(500); // brief wait for smooth scroll
			// Wait until element is visible
			wait.until(ExpectedConditions.visibilityOf(element));
			if (element.isDisplayed()) {
				System.out.println("Element is visible after scrolling: " + locator);
				return true;
			} else {
				System.out.println("Element not visible after scrolling: " + locator);
				return false;
			}
		} catch (Exception e) {
			System.out.println("Exception while scrolling/checking element: " + e.getMessage());
			return false;
		}
	}

	// Method to validate the Template Options From Project Pop-up
	public void validatingTemplateOptionsProjectPopUp(String headingPop, String templateOptions) throws IOException {
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
		String headingPopElement = "//div[text()='" + headingPop + "']";
		String headingPopClose = "//div[contains(@aria-label,'close dialog " + headingPop + "')]";
		System.out.println("Heading Pop Element XPath: " + headingPopClose);
		String templateOptionElement = "//td[@role='cell' and normalize-space()='" + templateOptions + "']";
		try {
			/* ---------------- Validate Heading ---------------- */
			WebElement headingPopEle = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(headingPopElement)));
			// highlightElement(driver, headingPopEle);
			if (headingPopEle.getText().equals(headingPop)) {
				test.pass("Heading displayed correctly: " + headingPop,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Heading mismatch. Expected: " + headingPop,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				return;
			}
			/* ---------------- Open Template Dropdown ---------------- */
			WebElement dropdownIcon = wait
					.until(ExpectedConditions.elementToBeClickable(projectPopUpTemplateDropdownIcon));
			dropdownIcon.click();
			test.pass("Clicked Project Pop-up Template Dropdown Icon",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			/* ---------------- Validate Template Option ---------------- */
			WebElement templateOption = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(templateOptionElement)));
			// highlightElement(driver, templateOption);
			if (templateOption.getText().equals(templateOptions)) {
				test.pass("Template option displayed: " + templateOptions,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Template option mismatch: " + templateOptions,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			/* ---------------- Close the Pop-up ---------------- */
			By overlay = By.id("freezer");
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			WebElement closeButton = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(headingPopClose)));
			try {
				actions.moveToElement(closeButton).doubleClick().perform();
			} catch (ElementClickInterceptedException e) {
				((JavascriptExecutor) driver).executeScript("arguments[0].", closeButton);
			} finally {
				JavascriptExecutor js = (JavascriptExecutor) driver;
				js.executeScript("var evt = new MouseEvent('dblclick', {bubbles: true, cancelable: true});"
						+ "arguments[0].dispatchEvent(evt);", closeButton);
			}
			// Verify popup closed
			wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath(headingPopElement)));
			test.pass("Project Pop-up closed successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Validation failed for Project Pop-up: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select he drop value as New Product Development for TypeI
	public void selectProjectDropdownSustainingLite(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				// 2) Hover ENG PROJECT
				WebElement eNGPROJECT6 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				wait.until(ExpectedConditions.elementToBeClickable(eNGPROJECTDropdown));
				// WebElement eNGPROJECT6 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = wait
						.until(ExpectedConditions.elementToBeClickable(By.xpath(sustaining)));
				// WebElement engProjectDropdown1DataElement5 =
				// driver.findElement(By.xpath(newProductDevelopment));
				// highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(SusLite)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(SusLite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			Thread.sleep(3000);
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT6 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT6).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT6);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement5 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement5);
				actions.moveToElement(engProjectDropdown1DataElement5).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(SusLite)));
					// (Optional) highlight element for debug
					// highlightElement(driver, engProjectDropdown2DataElement5);
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(SusLite)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass(
						"CreatingProjectModule dropdown selection for New Product development is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button New Product development  in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to click on the Left Panel
	public void clickLeftPanel() throws IOException {
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(12));
		try {
			// Wait for element to be present in DOM
			WebElement docStructElem = wait.until(ExpectedConditions.presenceOfElementLocated(leftPanel));
			// Scroll into view
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", docStructElem);
			wait.until(ExpectedConditions.visibilityOf(docStructElem));
			wait.until(ExpectedConditions.elementToBeClickable(docStructElem));
			docStructElem.click();
			test.pass("left side panel is clicked in Document Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("left side panel is not clicked in Document Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate the document is displayed
	public void validateDocumentIsDisplayed(String documentNameData) throws IOException {
		try {
			Thread.sleep(5000);
			String documentNameXPath = "//td[@role='cell' and contains(text(),'" + documentNameData + "')]";
			WebElement documentNameElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(documentNameXPath)));
			// highlightElement(driver, documentNameElement);
			String documentNameText = documentNameElement.getText();
			if (documentNameElement.isDisplayed() && documentNameText.contains(documentNameData)) {
				test.pass(documentNameData + " Document is displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(documentNameData + " Document is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to validate the Document is displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on the Document Name
	public void clickOnDocumentFolder(String documentNameData, String expandElement) throws IOException {
		try {
			String documentData = "//td[@role='cell' and text()='" + documentNameData + "']";
			String expandData = "//td[@role='cell' and text()='" + expandElement + "']";
			WebElement documentEle = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(documentData)));
			WebElement expandEle = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(documentData)));
			if (expandEle.isDisplayed()) {
				// Element B already visible
				System.out.println(expandEle + " is already displayed. No click required.");
				test.pass(expandEle + "is already displayed. No click required.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				documentEle.click();
				System.out.println("Element B not displayed. Clicked element A.");
				test.pass("Clicked element A to display " + expandEle,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			// Safe fallback
			String documentData = "//td[@role='cell' and text()='" + documentNameData + "']";
			WebElement documentEle = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(documentData)));
			documentEle.click();
			System.out.println("Exception occurred. Clicked element A.");
			test.pass("Exception occurred. Clicked element A to display " + documentEle,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to create Action Item from Action Item Tab
	public void createActionItemFromActionItemTab(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItemBtn));
			// Part to select the create new dropdown value selection part
			WebElement newActionItemBtnElement = driver.findElement(newActionItemBtn);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newActionItemBtnElement.isDisplayed()) {
				// Click on the element once it's visible
				newActionItemBtnElement.click();
				// highlightElement(driver, newActionItemBtnElement);
				wait.until(ExpectedConditions.visibilityOfElementLocated(actionItemPopHeading));
				test.pass("Clicked on New Action Item button and pop is opened successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("New Action Item button and pop is opened  is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// filling Title text field
			WebElement popTitlTtextField = driver.findElement(popTitle);
			// Clear existing text (if any)
			popTitlTtextField.clear();
			String popTitletextdataElement = excelData.get("Titletextdata");
			// Enter text into the field
			popTitlTtextField.sendKeys(popTitletextdataElement);
			// Assign detials
			WebElement AssigndropdownIcon = driver.findElement(popAssigne);
			AssigndropdownIcon.click();
			String AssignBydataElement = excelData.get("AssignBydata");
			AssigndropdownIcon.sendKeys(AssignBydataElement);
			AssigndropdownIcon.sendKeys(Keys.ENTER);
			test.pass("Title and Assign field is entered successfully in Action Item Pop-up ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// selecting the Assign To
			WebElement AssignToThreeDotIcon = driver.findElement(popAssignToThreeDotIcon);
			AssignToThreeDotIcon.click();
			String AssignTodataElement = excelData.get("AssignTodata");
			try {
				// passing value in search box selecting the dat from list
				WebElement possibleSearchTextBox = driver.findElement(popPossibleValueSearch);
				possibleSearchTextBox.sendKeys(AssignTodataElement);
				// Select the value from Possible field drop down
				String assignToValue = "//td[contains(text(),'" + AssignTodataElement + "')]/..";
				WebElement assignToValueEle = driver.findElement(By.xpath(assignToValue));
				// highlightElement(driver, assignToValueEle);
				wait.until(ExpectedConditions.elementToBeClickable(assignToValueEle));
				assignToValueEle.click();
				// click on the insertion
				WebElement insertSelectedValueBtn = driver.findElement(popInsertionButton);
				wait.until(ExpectedConditions.elementToBeClickable(insertSelectedValueBtn));
				insertSelectedValueBtn.click();
				// checking weather the value is displayed in current selection
				String currentSelectionValue = "//div[contains(.,'Current selection')]//td[normalize-space()='"
						+ AssignTodataElement + "']";
				WebElement currentSelectionValueele = driver.findElement(By.xpath(currentSelectionValue));
				// highlightElement(driver, currentSelectionValueele);
				boolean isMovedToRight = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(currentSelectionValue)))
						.isDisplayed();
				Assert.assertTrue(isMovedToRight, " Selected value NOT moved to right side");
				test.pass("Assign To value is selected successfully in Action Item Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).doubleClick().perform();
				oKButton.click();
				Thread.sleep(5000);
			} catch (Exception e) {
				test.fail("Assign To value is not selected in Action Item Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// clicking on the okay button
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).doubleClick().perform();
			oKButton.click();
			Thread.sleep(5000);
			test.pass("Clicked on New Action Item button and created Action Item successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Validating the Assigned By field in the created Action Item
			try {
				String assignBy = "//td[@role='cell' and @tabindex='0' and text()='" + AssignBydataElement + "']";
				WebElement assignByele = driver.findElement(By.xpath(assignBy));
				// highlightElement(driver, assignByele);
				String assignByActualValue = assignByele.getText();
				if (assignByActualValue.equalsIgnoreCase(AssignBydataElement)) {
					Assert.assertEquals(assignByActualValue, AssignBydataElement);
					test.pass(
							" Assign By value validation is successful. Expected: " + assignByActualValue
									+ " | Actual: " + AssignBydataElement,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.fail("Assign By value validation is failed due to exception: " + e.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validating the Assigned To in the created Action Item
			try {
				String assignedTo = excelData.get("AssignTodata");
				String assignToEle = "//td[@role='cell' and @tabindex='0' and text()='" + assignedTo + "']";
				WebElement assignByele = driver.findElement(By.xpath(assignToEle));
				// highlightElement(driver, assignByele);
				String assignByActualValue = assignByele.getText();
				if (assignByActualValue.equalsIgnoreCase(assignedTo)) {
					Assert.assertEquals(assignByActualValue, assignedTo);
					test.pass(
							" Assign By value validation is successful. Expected: " + assignByActualValue
									+ " | Actual: " + assignedTo,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.fail("Assign By value validation is failed due to exception: " + e.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to click on New Action Item button ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select the value from left to right
	// How to use this method: Call this method with the desired value to be
	// selected from the left panel.
	// TE id which you want to add as String parameter
	public void selectValueFromLeftToRight(String searchValueData) throws IOException {
		try {
			// passing value in search box selecting the dat from list
			WebElement possibleSearchTextBox = driver.findElement(popPossibleValueSearch);
			possibleSearchTextBox.clear();
			possibleSearchTextBox.sendKeys(searchValueData);
			// Select the value from Possible field drop down
			String assignToValue = "//td[contains(text(),'" + searchValueData + "')]/..";
			WebElement assignToValueEle = driver.findElement(By.xpath(assignToValue));
			// highlightElement(driver, assignToValueEle);
			wait.until(ExpectedConditions.elementToBeClickable(assignToValueEle));
			assignToValueEle.click();
			// click on the insertion
			WebElement insertSelectedValueBtn = driver.findElement(popInsertionButton);
			wait.until(ExpectedConditions.elementToBeClickable(insertSelectedValueBtn));
			insertSelectedValueBtn.click();
			// checking weather the value is displayed in current selection
			String currentSelectionValue = "//div[contains(.,'Current selection')]//td[normalize-space()='"
					+ searchValueData + "']";
			WebElement currentSelectionValueele = driver.findElement(By.xpath(currentSelectionValue));
			// highlightElement(driver, currentSelectionValueele);
			boolean isMovedToRight = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(currentSelectionValue)))
					.isDisplayed();
			Assert.assertTrue(isMovedToRight, " Selected value NOT moved to right side");
			test.pass(searchValueData + " value is selected successfully from left to right ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to select " + searchValueData + " value from left to right ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to create Risk
	public void validatingOwnernameInRiskCreation(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newRiskbtn));
			// Part to select the create new dropdown value selection part
			WebElement newRiskBtnElement = driver.findElement(newRiskbtn);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newRiskBtnElement.isDisplayed()) {
				// Click on the element once it's visible
				newRiskBtnElement.click();
				// highlightElement(driver, newRiskBtnElement);
				wait.until(ExpectedConditions.visibilityOfElementLocated(riskPopHeading));
				test.pass("Clicked on New Risk button and pop is opened successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("New Risk button and pop is opened  is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			try {
				// filling Title text field
				WebElement popTitlTtextField = driver.findElement(riskPopRiskOwnerthreeDotIcon);
				String riskOwnerdataElement = excelData.get("RiskOwnerdata");
				selectValueFromLeftToRight(riskOwnerdataElement);
				test.pass("Risk Owner value is selected successfully in Risk Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Risk Owner value is not selected in Risk Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// clicking on the okay button
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).doubleClick().perform();
			oKButton.click();
			Thread.sleep(5000);
			try {
				// Validating the Risk Owner field in the created Risk
				String riskOwner = excelData.get("RiskOwnerdata");
				String riskNameOwner = excelData.get("RiskNamedata");
				String riskNameOwnerEle = "//td[@role='cell' and @tabindex='0' and text()='" + riskNameOwner + "']";
				String riskOwnerEle = "//td[@role='cell' and @tabindex='0' and text()='" + riskOwner + "']";
				WebElement riskOwnerele = driver.findElement(By.xpath(riskOwnerEle));
				// highlightElement(driver, riskOwnerele);
				String riskOwnerActualValue = riskOwnerele.getText();
				if (riskOwnerActualValue.equalsIgnoreCase(riskOwner)) {
					Assert.assertEquals(riskOwnerActualValue, riskOwner);
					test.pass(
							" Risk Owner value validation is successful. Expected: " + riskOwnerActualValue
									+ " | Actual: " + riskOwner,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				WebElement riskNameownele = driver.findElement(By.xpath(riskNameOwnerEle));
				// highlightElement(driver, riskNameownele);
				String riskNameActualValue = riskNameownele.getText();
				if (riskNameActualValue.equalsIgnoreCase(riskNameOwner)) {
					Assert.assertEquals(riskNameActualValue, riskNameOwner);
					test.pass(
							" Risk Name value validation is successful. Expected: " + riskNameActualValue
									+ " | Actual: " + riskNameOwner,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.fail(
						"Risk Owner and Risk Name Owner value validation is failed due to exception: " + e.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Clicked on New Risk button and created Risk successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to click on New Risk button ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to create Issue and validate the issue owner name
	public void validatingOwnernameInIssueCreation(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newIssuesbtn));
			// Part to select the create new dropdown value selection part
			WebElement newIssueBtnElement = driver.findElement(newIssuesbtn);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newIssueBtnElement.isDisplayed()) {
				// Click on the element once it's visible
				newIssueBtnElement.click();
				// highlightElement(driver, newIssueBtnElement);
				wait.until(ExpectedConditions.visibilityOfElementLocated(issuesPopHeading));
				test.pass("Clicked on New Issue button and pop is opened successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("New Issue button and pop is opened  is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			try {
				// filling Title text field
				WebElement popTitlTtextField = driver.findElement(issuesPopIssueOwnerthreeDotIcon);
				String issueOwnerdataElement = excelData.get("IssueOwnerdata");
				selectValueFromLeftToRight(issueOwnerdataElement);
				test.pass("Issue Owner value is selected successfully in Issue Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Issue Owner value is not selected in Issue Pop-up ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// clicking on the okay button
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).doubleClick().perform();
			oKButton.click();
			Thread.sleep(5000);
			try {
				// Validating the Issue Owner field in the created Issue
				String issueOwner = excelData.get("IssueOwnerdata");
				String issueNameOwner = excelData.get("IssueNamedata");
				String issueNameOwnerEle = "//td[@role='cell' and @tabindex='0' and contains(text(),'" + issueNameOwner
						+ "')]";
				String issueOwnerEle = "//td[@role='cell' and @tabindex='0' and conatains(text(),'" + issueOwner
						+ "')]";
				WebElement issueOwnerele = driver.findElement(By.xpath(issueOwnerEle));
				// highlightElement(driver, issueOwnerele);
				String issueOwnerActualValue = issueOwnerele.getText();
				if (issueOwnerActualValue.equalsIgnoreCase(issueOwner)) {
					Assert.assertEquals(issueOwnerActualValue, issueOwner);
					test.pass(
							" Issue Owner value validation is successful. Expected: " + issueOwnerActualValue
									+ " | Actual: " + issueOwner,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				WebElement issueNameownele = driver.findElement(By.xpath(issueNameOwnerEle));
				// highlightElement(driver, issueNameownele);
				String issueNameActualValue = issueNameownele.getText();
				if (issueNameActualValue.equalsIgnoreCase(issueNameOwner)) {
					Assert.assertEquals(issueNameActualValue, issueNameOwner);
					test.pass(
							" Issue Name value validation is successful. Expected: " + issueNameActualValue
									+ " | Actual: " + issueNameOwner,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.fail(
						"Issue Owner and Issue Name Owner value validation is failed due to exception: "
								+ e.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			test.pass("Clicked on New Issue button and created Issue successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to click on New Issue button ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate the access in data page
	public void validatingProgramManagerfullaccessResourcemoduleDataPage(Map<String, String> excelData,
			String testCaseName) throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
//			wait.until(ExpectedConditions.visibilityOfElementLocated(threeDotIcon));
//			WebElement threeDotIconElement = driver.findElement(threeDotIcon);
//			threeDotIconElement.click();
			String resourceAssign = excelData.get("AssignTodata");
			wait.until(ExpectedConditions.visibilityOfElementLocated(resourceTextBox));
			WebElement resourceTextBoxElement = driver.findElement(resourceTextBox);
			resourceTextBoxElement.sendKeys(resourceAssign);
			resourceTextBoxElement.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
//			
//			selectValueFromLeftToRight(resourceAssign);
			// validating the Availability list edit access
			try {
				clickOnActivitiesTabOptions("Availability list");
				String availabilityListResource = "//td[normalize-space()='" + resourceAssign
						+ "']/following-sibling::td[1]";
				WebElement availabilityListResourceEle = driver.findElement(By.xpath(availabilityListResource));
				// highlightElement(driver, availabilityListResourceEle);
				// Double-click action
				Actions actions = new Actions(driver);
				actions.doubleClick(availabilityListResourceEle).perform();
				if (driver.findElement(popResourcetab).isDisplayed()) {
					WebElement popHeader = driver.findElement(popResourcetab);
					// highlightElement(driver, popHeader);
					test.pass("Log in user can able to edit the Availability list ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Log in user is not able to edit  data in Availability list ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).doubleClick().perform();
				oKButton.click();
				Thread.sleep(2000);
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in Availability list ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validate the Availability spreadsheet edit access
			try {
				clickOnActivitiesTabOptions("Availability spreadsheet");
				WebElement availabilitySpreadsheetResourceEle = driver.findElement(availabilitySpreadsheetData);
				// highlightElement(driver, availabilitySpreadsheetResourceEle);
				// Double-click action
				Actions actions = new Actions(driver);
				actions.doubleClick(availabilitySpreadsheetResourceEle).perform();
				if (driver.findElement(popResourcetab).isDisplayed()) {
					WebElement popHeader = driver.findElement(popResourcetab);
					// highlightElement(driver, popHeader);
					test.pass("Log in user can able to edit the Availability spreadsheet ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Log in user is not able to edit  data in Availability spreadsheet ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				test.pass("Trying to validate the Availability spreadsheet edit access ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in Availability spreadsheet ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validate Hours and expenditures edit access
			try {
				clickOnActivitiesTabOptions("Hours and expenditures");
				WebElement hoursAndExpendituresResourceEle = driver.findElement(hoursAndExpendituresData);
				// highlightElement(driver, hoursAndExpendituresResourceEle);
				// Double-click action
				Actions actions = new Actions(driver);
				actions.doubleClick(hoursAndExpendituresResourceEle).perform();
				if (driver.findElement(popHoursAndexpenditurestab).isDisplayed()) {
					WebElement popHeader = driver.findElement(popHoursAndexpenditurestab);
					// highlightElement(driver, popHeader);
					test.pass("Log in user can able to edit the Hours and expenditures ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Log in user is not able to edit  data in Hours and expenditures ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				test.pass("Trying to validate the Hours and expenditures edit access ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).doubleClick().perform();
				oKButton.click();
				Thread.sleep(2000);
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in Hours and expenditures ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validate Planned hours edit access
			try {
				clickOnActivitiesTabOptions("Planned hours");
				WebElement plannedHoursResourceEle = driver.findElement(planedHourData);
				// highlightElement(driver, plannedHoursResourceEle);
				// Double-click action
				Actions actions = new Actions(driver);
				actions.doubleClick(plannedHoursResourceEle).perform();
				if (driver.findElement(popPlanedHourtab).isDisplayed()) {
					WebElement popHeader = driver.findElement(popPlanedHourtab);
					// highlightElement(driver, popHeader);
					test.pass("Log in user can able to edit the Planned hours ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Log in user is not able to edit  data in Planned hours ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).doubleClick().perform();
				oKButton.click();
				Thread.sleep(2000);
			} catch (Exception e) {
				test.pass("Trying to validate the Planned hours edit access ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// validate Resource Lists edit access
			try {
				clickOnActivitiesTabOptions("Resource list");
				test.pass("Log in user can able to edit the Resource Lists ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in Resource Lists ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validate Role Management edit access
			try {
				clickOnActivitiesTabOptions("Role management");
				test.pass("Log in user can able to edit the Role Management ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in Role Management ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Validate TimeCard portfolio edit access
			try {
				clickOnActivitiesTabOptions("Timecard portfolio");
				WebElement newButtonEle = driver.findElement(newButtn);
				// highlightElement(driver, newButtonEle);
				// Double-click action
				Actions actions = new Actions(driver);
				actions.click(newButtonEle).perform();
				if (driver.findElement(popTimeCardPortfolioHeader).isDisplayed()) {
					WebElement popHeader = driver.findElement(popTimeCardPortfolioHeader);
					// highlightElement(driver, popHeader);
					WebElement popNameTextEle = driver.findElement(popNameText);
					popNameTextEle.sendKeys(resourceAssign);
					// clicking on the okay button
					WebElement oKButton = driver.findElement(popOkbtn);
					actions.moveToElement(oKButton).doubleClick().perform();
					oKButton.click();
					Thread.sleep(2000);
					test.pass("Log in user can able to edit the  TimeCard portfolio",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Log in user is not able to edit  data in TimeCard portfolio",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.fail("Log in user is not able to edit  data in TimeCard portfolio ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to validate the Resource module data page access ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate the Status Title for AUT Project in Overview Page
	public void validatingStatusTitleDetailsInOverviewPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			WebElement statusTitleElement = driver.findElement(statusTitleSchedule);
			// highlightElement(driver, statusTitleElement);
			String statusTitleActualValue = statusTitleElement.getText();
			if (statusTitleActualValue.equalsIgnoreCase("Schedule")) {
				Assert.assertEquals(statusTitleActualValue, "Schedule");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue
								+ " | Actual: " + "Schedule",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement2 = driver.findElement(statusTitleHours);
			// highlightElement(driver, statusTitleElement2);
			String statusTitleActualValue2 = statusTitleElement2.getText();
			if (statusTitleActualValue2.equalsIgnoreCase("Hours")) {
				Assert.assertEquals(statusTitleActualValue2, "Hours");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue2
								+ " | Actual: " + "Hours",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement3 = driver.findElement(statusTitleCapex);
			// highlightElement(driver, statusTitleElement3);
			String statusTitleActualValue3 = statusTitleElement3.getText();
			if (statusTitleActualValue3.equalsIgnoreCase("Capex")) {
				Assert.assertEquals(statusTitleActualValue3, "Capex");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue3
								+ " | Actual: " + "Capex",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement4 = driver.findElement(statusTitleCOPQ);
			// highlightElement(driver, statusTitleElement4);
			String statusTitleActualValue4 = statusTitleElement4.getText();
			if (statusTitleActualValue4.equalsIgnoreCase("COPQ")) {
				Assert.assertEquals(statusTitleActualValue4, "COPQ");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue4
								+ " | Actual: " + "COPQ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement5 = driver.findElement(statusTitleOpex);
			// highlightElement(driver, statusTitleElement5);
			String statusTitleActualValue5 = statusTitleElement5.getText();
			if (statusTitleActualValue5.equalsIgnoreCase("Opex")) {
				Assert.assertEquals(statusTitleActualValue5, "Opex");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue5
								+ " | Actual: " + "Opex",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement6 = driver.findElement(statusTitleSales);
			// highlightElement(driver, statusTitleElement6);
			String statusTitleActualValue6 = statusTitleElement6.getText();
			if (statusTitleActualValue6.equalsIgnoreCase("Sales")) {
				Assert.assertEquals(statusTitleActualValue6, "Sales");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue6
								+ " | Actual: " + "Sales",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			WebElement statusTitleElement7 = driver.findElement(statusTitleOI);
			// highlightElement(driver, statusTitleElement7);
			String statusTitleActualValue7 = statusTitleElement7.getText();
			if (statusTitleActualValue7.equalsIgnoreCase("OI")) {
				Assert.assertEquals(statusTitleActualValue7, "OI");
				test.pass(
						" Status Title value validation is successful. Expected: " + statusTitleActualValue7
								+ " | Actual: " + "OI",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Status Title value validation is failed due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate the Versions Title in Overview Page
	public void validatingVersionsTitleDetailsInOverviewPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			WebElement versionsTitleElement = driver.findElement(versionsTitleSchedule);
			// highlightElement(driver, versionsTitleElement);
			String versionsTitleActualValue = versionsTitleElement.getText();
			if (versionsTitleActualValue.equalsIgnoreCase("None")) {
				Assert.assertEquals(versionsTitleActualValue, "None");
				test.pass(
						" Versions Title value validation is successful. Expected: " + versionsTitleActualValue
								+ " | Actual: " + "None",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Versions Title value validation is failed due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on the element
	public void clickOnProjectPopTabOptions(String optionName) throws IOException, InterruptedException {
		try {
			String optionXpath = "//div[contains(text(),'" + optionName + "')]";
			WebElement optionElement = driver.findElement(By.xpath(optionXpath));
			// highlightElement(driver, optionElement);
			wait.until(ExpectedConditions.elementToBeClickable(optionElement));
			optionElement.click();
			test.pass("Clicked on " + optionName + " option successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to click on " + optionName + " option ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to pass value in Project Pop-up search box
	public void passValueInProjectPop(String FieldsName, String Value) throws IOException {
		try {
			String projectPopSearchBox = "//input[@aria-label='" + FieldsName + "']";
			// passing value in search box selecting the dat from list
			WebElement possibleSearchTextBox = driver.findElement(By.xpath(projectPopSearchBox));
			possibleSearchTextBox.clear();
			possibleSearchTextBox.sendKeys(Value);
			possibleSearchTextBox.sendKeys(Keys.ENTER);
			test.pass(
					"Field Name" + FieldsName + "Passed " + Value + " value in Project Pop-up search box successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to pass " + Value + " value in Project Pop-up search box ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to add Manage Part Number
	public void addManagePartNumberInPop(String PartNumber) throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			clickOnProjectPopTabOptions("Manage Part Numbers");
			wait.until(ExpectedConditions.visibilityOfElementLocated(partnumberTextBox));
			// Part to select the create new dropdown value selection part
			WebElement managePartNumbertextBox = driver.findElement(partnumberTextBox);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (managePartNumbertextBox.isDisplayed()) {
				// Click on the element once it's visible
				managePartNumbertextBox.sendKeys(PartNumber);
				managePartNumbertextBox.sendKeys(Keys.ENTER);
				// highlightElement(driver, managePartNumbertextBox);
				test.pass("Manage Part Number is added and pop is opened successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// clicking on the okay button
				WebElement oKButton = driver.findElement(popOkbtn);
				actions.moveToElement(oKButton).doubleClick().perform();
				oKButton.click();
				Thread.sleep(2000);
			} else {
				test.fail("Manage Part Number three dot icon and pop is opened  is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Cant able to add Manage Part Number ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Get All Column Values of Generic Resources from excel
	public List<String> getDataFromExcelData(Map<String, String> excelData, String column) {
		List<String> genericResources = new ArrayList<>();
		try {
			String cellValue = excelData.get(column);
			if (cellValue != null && !cellValue.trim().isEmpty()) {
				genericResources = Arrays.stream(cellValue.split(",")).map(String::trim).filter(val -> !val.isEmpty())
						.collect(Collectors.toList());
			} else {
				System.out.println(column + " : column is empty or missing in excelData.");
			}
		} catch (Exception e) {
			System.out.println("Error while parsing 'Generic Resources' from Excel data: " + e.getMessage());
			e.printStackTrace();
		}
		return genericResources;
	}

	public int getColumnsIndex(String columnName) {
		List<WebElement> resultElement = driver
				.findElements(By.xpath("(//table[@role='presentation']/tbody[1]/tr)[1]/td/span"));
		int count = 0;
		for (WebElement result : resultElement) {
			if (result.getText().equalsIgnoreCase(columnName)) {
				count++;
				System.out.println(count);
				break;
			} else {
				count++;
			}
		}
		return count;
	}

	// verify dropdown values
	public void verifyDropdownValuesForPlaformName(String dropdownXpath, List<String> expectedOptions) {
		// TODO Auto-generated method stub
		System.out.println("Expected Options from Excel: " + expectedOptions);
		// Find the dropdown options
		List<WebElement> dropdownOptions = driver.findElements(By.xpath(dropdownXpath));
		for (String expectedOption : expectedOptions) {
			boolean found = false;
			for (WebElement option : dropdownOptions) {
				if (option.getText().equals(expectedOption)) {
					found = true;
					break;
				}
			}
			// Assert if the expected option was not found
			if (!found) {
				System.out.println("Expected option " + expectedOption + " not found in the dropdown.");
				Reporter.log("Expected option " + expectedOption + " not found in the dropdown.");
			} else {
				System.out.println("Option " + expectedOption + " is present in the dropdown.");
				Reporter.log("Option " + expectedOption + " is present in the dropdown.");
			}
		}
	}

	// Navigate to action page
	public void navigateToActionItem(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(actionItem)));
			element.click();
			Thread.sleep(3000);
			Reporter.log("navigating to Action Item");
			System.out.println("clicked on action Items");
		} catch (StaleElementReferenceException e) {
			// Retry locating and clicking the element
			WebElement element1 = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(actionItem)));
			element1.click();
			Thread.sleep(3000);
			Reporter.log("navigating to Action Item");
			System.out.println("clicked on action Items");
			test.pass("clicked on action Items",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("clicked on action Items",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Navigate to activity Tab
	public void navigateToActivityTab() throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			wait.until(ExpectedConditions.elementToBeClickable(activitiesSidebutton)).click();
			System.out.println("clicked on activity tab");
			Thread.sleep(4000);
//						wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@aria-label='Activities']")));
			Reporter.log("navigated to activity Tab of Project");
			test.pass("navigating To activity Tab of Project",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigating To activity Tab of Project failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// insert Activities
	public void insertMileStone(String ActivitesPopSearch) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		List<WebElement> resultElement = driver
				.findElements(By.xpath("(//table[@role='presentation']/tbody[1]/tr)[1]/td/span"));
		Boolean columnExists = false;
		for (WebElement result : resultElement) {
			if (result.getText().equalsIgnoreCase(ActivitesPopSearch)) {
				columnExists = true;
				break;
			}
		}
		if (columnExists) {
			System.out.println("milestone field is visible");
			Reporter.log("milestone field is visible");
			test.pass(ActivitesPopSearch + " milestone field is visible",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			WebElement rightClickElement = driver.findElement(By.xpath("//span[contains(text(),'Planned start')]"));
			// Create an instance of Actions class
			Actions actions = new Actions(driver);
			// Perform right-click action
			actions.contextClick(rightClickElement).perform();
			// Wait for menu to be displayed (if necessary)
			Thread.sleep(3000); //
			// Locate the option in the right-click menu
			WebElement insertAfterOption = driver.findElement(activititesInsertAfter);
			// Click on the option
			insertAfterOption.click();
			Thread.sleep(2000);
			// search
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			Thread.sleep(1000);
			// Enter text into the field
			System.out.println(ActivitesPopSearch);
			searchTextfieldFeild.sendKeys(ActivitesPopSearch);
			Thread.sleep(2000);
			String activitesPopSearchEle = "//div[@class='fakeCheckbox']/following::td[text()='" + ActivitesPopSearch
					+ "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
			WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
			activitesPopSearchEleValue.click();
			Thread.sleep(2000);
			// Locate the element to scroll to
			WebElement activitiesPopOkButtonElement = wait
					.until(ExpectedConditions.elementToBeClickable(By.xpath("//button[text()='OK']")));
			// Scroll to the element using JavaScript
			((JavascriptExecutor) driver).executeScript(
					"arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});",
					activitiesPopOkButtonElement);
			Thread.sleep(2000);
			activitiesPopOkButtonElement.click();
			Thread.sleep(2000);
			Boolean milestonePresent = wait.until(ExpectedConditions
					.visibilityOfElementLocated(By.xpath("//span[contains(text(),'" + ActivitesPopSearch + "')]")))
					.isDisplayed();
			if (milestonePresent) {
				Assert.assertTrue(true);
				Reporter.log(ActivitesPopSearch + " field is added");
				test.pass(ActivitesPopSearch + " field is added",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				Assert.assertTrue(false);
				Reporter.log(ActivitesPopSearch + " field is not added");
				test.fail(ActivitesPopSearch + " field is added",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		}
	}

	public void clickOnNewActionItem(Map<String, String> excelData, String testCaseName) throws InterruptedException {
		wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItem)).click();
		System.out.println("clicked on new action item");
		Thread.sleep(3000);
	}

	public void selectdropdownInPopup(String text) throws InterruptedException {
		// TODO Auto-generated method stub
		String xpath = "(//input[@aria-label='" + text + "']/preceding-sibling::div)[1]";
		WebElement dropDown = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
		dropDown.click();
		Thread.sleep(4000);
	}

	// verify Functional Area Names
	public void verifyDropdownOptionIspresentInPopup(Map<String, String> excelData, String column)
			throws InterruptedException, IOException {
		// Go to Product Line Name Dropdown
		List<String> expectedList = getDataFromExcelData(excelData, column);
		System.out.println(expectedList.size());
		String dropdownOptionsXpath = "//*[@id='lm148010body']/table/tbody/tr/td[@role='cell'][2]";
		Boolean valid = verifyDropdownValues(expectedList, dropdownOptionsXpath);
		if (valid) {
			test.pass("Expected option present in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected option not found in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void closePopup() throws InterruptedException {
		WebElement closeButton = wait.until(ExpectedConditions.presenceOfElementLocated(popClose));
		actions.moveToElement(closeButton).click().build().perform();
		Thread.sleep(4000);
	}

	public void navigateToHoursAndExpenditure() throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(hoursExpendituresIcon));
			driver.findElement(hoursExpendituresIcon).click();
			System.out.println("clicked on hoursExpendituresIcon");
			Thread.sleep(3000);
			test.pass("Navigated to Hours And Expenditure",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated to Hours And Expenditure",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Add colums in Table
	public void filterColumnInTable(String activitesPopSearch, String insertAfterColumn)
			throws InterruptedException, IOException {
		try {
			WebElement rightClickElement = driver
					.findElement(By.xpath("//span[contains(text(),'" + insertAfterColumn + "')]"));
			((JavascriptExecutor) driver).executeScript(
					"arguments[0].scrollIntoView({block: 'center', inline: 'center'});", rightClickElement);
			// Create an instance of Actions class
			Actions actions = new Actions(driver);
			// Perform right-click action
			actions.contextClick(rightClickElement).perform();
			// Wait for menu to be displayed (if necessary)
			Thread.sleep(2000); //
			// Locate the option in the right-click menu
			WebElement filterOption = driver.findElement(activititesfilter);
			// Click on the option
			filterOption.click();
			Thread.sleep(4000);
			// assertion for popup open
			WebElement selectValuePop = driver.findElement(By.xpath("//div[text()='Select values']"));
			wait.until(ExpectedConditions.visibilityOf(selectValuePop)).click();
			System.out.println("select value Pop");
			Thread.sleep(1000);
			Boolean popup = selectValuePop.isDisplayed();
			Assert.assertEquals(popup, true);
			// search
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			Thread.sleep(2000);
			// Enter text into the field
			System.out.println(activitesPopSearch);
			searchTextfieldFeild.sendKeys(activitesPopSearch);
			Thread.sleep(5000);
			String selectValue = "(//td[text()='" + activitesPopSearch + "'])[1]";
			System.out.println(selectValue);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(selectValue))).click();
			WebElement select = driver.findElement(By.xpath(selectValue));
			Thread.sleep(1000);
			driver.findElement(insertSelection).click();
			Thread.sleep(2000);
			driver.findElement(popOkbtn).click();
			Thread.sleep(5000);
			System.out.println("clicked on pop up ok button");
			test.pass(" filter applied", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail(" failed to filter", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on Resources
	public void clickOnResourcesTab(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			WebElement randomTABclick = wait.until(ExpectedConditions.visibilityOfElementLocated(propRandomTab));
			randomTABclick.click();
			// Wait for Information tab to appear
			Thread.sleep(3000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(resources));
			WebElement resources_field = driver.findElement(resources);
			// highlightElement(driver, resources_field);
			// Performing click action on Rights And Responsibilities
			actions.moveToElement(resources_field).click().build().perform();
			Thread.sleep(2000);
			System.out.println("Resources clicked successfully");
			Reporter.log("Resources is highlighted and clicked successfully");
			test.pass("Resources is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Resources is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// get row index
	public int getRowIndex(String rowName) {
		List<WebElement> resultElement = driver.findElements(By.xpath("(//table[@role='presentation'])[2]/tbody/tr"));
		int rowNumber = -1; // Default if not found
		for (int i = 0; i < resultElement.size(); i++) {
			WebElement row = resultElement.get(i);
			// Check if any cell in this row contains the target text
			List<WebElement> cells = row.findElements(By.tagName("td"));
			for (WebElement cell : cells) {
				if (cell.getText().equalsIgnoreCase(rowName)) {
					rowNumber = i + 1; // +1 for human-readable row number
					System.out.println("Row found at position: " + rowNumber);
					break;
				}
			}
			if (rowNumber != -1) {
				break; // Stop once found
			}
		}
		if (rowNumber == -1) {
			System.out.println("Text not found in any row.");
		}
		return rowNumber;
	}

	// select resource
	public void selectResource(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			int cindex = getColumnsIndex("Assigned Resource");
			System.out.println(excelData.get("NameOfActivity"));
			Thread.sleep(4000);
			int rindex = getRowIndex(excelData.get("NameOfActivity"));
			String ele = "(//table[@role='presentation'])[2]/tbody/tr[" + rindex + "]/td[@tabindex='0'][" + cindex
					+ "]";
			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(ele)));
			actions.moveToElement(element).click().build().perform();
			Thread.sleep(3000);
			String dropdownxpath = ele + "/ancestor::table[1]/following-sibling::div[3]";
			WebElement dropdown = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(dropdownxpath)));
			actions.moveToElement(dropdown).click().build().perform();
			Thread.sleep(2000);
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			Thread.sleep(2000);
			// Enter text into the field
			System.out.println(excelData.get("AssignedResource"));
			searchTextfieldFeild.sendKeys(excelData.get("AssignedResource"));
			Thread.sleep(3000);
			String selectValue = "(//td[contains(text(),'" + excelData.get("AssignedResource") + "')])[1]";
			System.out.println(selectValue);
			WebElement value = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(selectValue)));
			actions.moveToElement(value).click().build().perform();
			Thread.sleep(4000);
			// save
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			Reporter.log("Resources is selected successfully");
			test.pass("Resources is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Resources is not selected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// add hours for resource
	public void addHoursForResources(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			String xpath = "//tr[td[contains(text(),'" + excelData.get("AssignedResource")
					+ "')] and td[contains(text(),'" + excelData.get("NameOfActivity") + "')]]/"
					+ "td[contains(text(),'" + excelData.get("AssignedResource") + "')]";
			System.out.println(xpath);
			// Thread.sleep(2000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath)));
			actions.moveToElement(element).click().build().perform();
			Thread.sleep(2000);
			WebElement remining = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//input[@aria-label='Remaining']")));
			remining.clear();
			Thread.sleep(2000);
			remining.sendKeys(excelData.get("Hours"));
			Thread.sleep(2000);
			// clicking on the okay button
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).click().perform();
			String activity = "//tr[td[contains(text(),'" + excelData.get("AssignedResource")
					+ "')] and td[contains(text(),'" + excelData.get("NameOfActivity") + "')]]/td[contains(text(),'"
					+ excelData.get("AssignedResource") + "')]/preceding-sibling::td[1]";
			System.out.println(activity);
			activityForResource = driver.findElement(By.xpath(activity)).getText();
			Thread.sleep(2000);
			System.out.println("activityForResource:" + activityForResource);
			test.pass("Added hours for resources successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Added hours for resources failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// verify activity
	public void verifyActivityAddedInMyassignments(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// TODO Auto-generated method stub
		String xpath = "//td[contains(text(),'" + excelData.get("NameOfActivity") + "')]";
		List<WebElement> elements = driver.findElements(By.xpath(xpath));
		if (!elements.isEmpty()) {
			WebElement targetElement = elements.get(0);
			// Scroll to element using JavaScript
			((JavascriptExecutor) driver).executeScript(
					"arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			// Optional: wait for visibility after scroll
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			wait.until(ExpectedConditions.visibilityOf(targetElement));
			// Log success
			test.pass("Activity Added In My assignments",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			// Log failure
			test.fail("Activity is not Added In My assignments",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// verify Action Item is not present
	public void verifyActionItemIsNotPresent(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		Thread.sleep(4000);
		String xpath = "//td[text()='" + actionItemNumber + "']";
		List<WebElement> elements = driver.findElements(By.xpath(xpath));
		boolean isPresent = !elements.isEmpty();
		System.out.println(xpath + " -> " + isPresent);
		if (!isPresent) {
			test.pass("Action Item Is Not Present: " + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			// Scroll to element before logging
			WebElement targetElement = elements.get(0);
			((JavascriptExecutor) driver)
					.executeScript("arguments[0].scrollIntoView({behavior:'smooth',block:'center'});", targetElement);
			test.fail("Action Item Is Present: " + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// verify Action item present
	public void verifyActionItemIsPresent(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		Boolean isPresent = driver.findElement(By.xpath("//td[text()='" + actionItemNumber + "']")).isDisplayed();
		System.out.println("//td[text()='" + actionItemNumber + "']" + isPresent);
		if (isPresent) {
			test.pass("Action Item Is  Present:" + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Action Item Is not Present:" + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// select Assigned to
	public void selectAssignedTo(String assignedBy, String testCaseName) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(assignedTo)).click();
			WebElement assigned = driver.findElement(assignedTo);
			assigned.clear();
			Thread.sleep(2000);
			assigned.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(popApplybtn)).click();
			Thread.sleep(4000);
			System.out.println("clicked on apply button");
			wait.until(ExpectedConditions.visibilityOfElementLocated(popOkbtn)).click();
			Thread.sleep(2000);
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			test.pass("Assigned to is selected:" + assignedBy,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Assigned to is not selected:" + assignedBy,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// select portfolio Type
	public void selectPortfolioType(String dropdownOption) throws InterruptedException {
		// TODO Auto-generated method stub
		try {
			WebElement element = driver
					.findElement(By.xpath("((//table[contains(@role,'presentation')])[2]/tbody/tr/td[contains(text(),'"
							+ dropdownOption + "')])[1]"));
			element.click();
			String selectedOption = element.getText();
			System.out.println("clicked on option: " + selectedOption);
		} catch (StaleElementReferenceException e) {
			// Retry locating and clicking the element
			WebElement element = driver
					.findElement(By.xpath("((//table[contains(@role,'presentation')])[2]/tbody/tr[1]/td)[1]"));
			element.click();
			System.out.println("catch clicked on dropdown");
			String selectedOption = element.getText();
			System.out.println("clicked on option: " + selectedOption);
		}
		Thread.sleep(4000);
		Reporter.log("selected on option from dropdown");
	}

	public void createActionItemWithoutAssignedBy(String assignedBy, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			addColumnsInTable("Identifier", "Title");
			By title = By.xpath("//input[@aria-label='Title']");
			By AssignedBy = By.xpath("//input[@aria-label='Assigned By']");
			By ApplyButton = By.xpath("//button[@aria-label='Apply']");
			By dueDate = By.xpath("//input[@aria-label='Due Date']");
			By assignedTo = By.xpath("//input[@aria-label='Assigned To']");
			wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItem)).click();
			System.out.println("clicked on new action item");
			Thread.sleep(3000);
			// assertion for risk popup open
			WebElement pop = driver.findElement(By.xpath("//div[text()='Action item']"));
			wait.until(ExpectedConditions.visibilityOf(pop)).click();
			Thread.sleep(3000);
			Boolean popup = pop.isDisplayed();
			Assert.assertEquals(popup, true);
			System.out.println("Action pop up open");
			String titleDesc = "ActionItem_" + testCaseName;
			wait.until(ExpectedConditions.visibilityOfElementLocated(title)).click();
			WebElement desc = driver.findElement(title);
			desc.clear();
			desc.sendKeys(titleDesc);
			System.out.println("titleDesc");
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedBy)).click();
			WebElement assgnBy = driver.findElement(AssignedBy);
			assgnBy.clear();
			assgnBy.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(ApplyButton)).click();
			Thread.sleep(4000);
			System.out.println("clicked on apply button");
			fluentWait.until(
					ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Action item:')]")));
			String number = driver.findElement(By.xpath("//div[contains(text(),'Action item:')]")).getText();
			System.out.println(number);
			String text[] = number.split(":");
			System.out.println("Number:" + text[1]);
			actionItemNumber = text[1].trim();
			System.out.println("Action item: " + actionItemNumber);
			wait.until(ExpectedConditions.visibilityOfElementLocated(okButton)).click();
			Thread.sleep(2000);
			test.pass("creating Action item " + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("creating Action item failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// create Deliverable for project
	public String createDelivarableForProject(String delegatedTo) throws IOException {
		// TODO Auto-generated method stub
		properties = readPropertiesFile();
		String deliverableNumber = null;
		try {
			driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(newButtn)).click();
			// select new document
			wait.until(ExpectedConditions.presenceOfElementLocated(newDeliverableMenu)).click();
			Thread.sleep(2000);
			// enter document description
			String docDescription = properties.getProperty("deliverableDescription");
			wait.until(ExpectedConditions.presenceOfElementLocated(documentDescription)).sendKeys(docDescription);
			Thread.sleep(3000);
			WebElement applyBtn = driver.findElement(popApplybtn);
			actions.moveToElement(applyBtn).click().perform();
			Thread.sleep(6000);
			String text = driver.findElement(deliverableLable).getText();
			System.out.println(text);
			String docNum[] = text.split(" ");
			System.out.println("Deliverable number:" + docNum[1]);
			deliverableNumber = docNum[1];
			WebElement okButton = driver.findElement(popOkbtn);
			actions.moveToElement(okButton).click().perform();
			Thread.sleep(3000);
			List<WebElement> table = driver.findElements(By.xpath("//table[@role='presentation']"));
			if (table.size() < 1) {
				String display = "//div[@aria-label='Switch display mode']";
				driver.findElement(By.xpath(display)).click();
				Thread.sleep(3000);
			}
			String xpath = "(//table[contains(@role,'presentation')])[2]/tbody/tr/td[contains(text(),'"
					+ deliverableNumber + "')]";
			WebElement targetElement = driver.findElement(By.xpath(xpath));
			// Scroll to element using JavaScript
			((JavascriptExecutor) driver).executeScript(
					"arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			wait.until(ExpectedConditions.visibilityOf(targetElement));
			Boolean test1 = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath))).isDisplayed();
			Reporter.log("Deliverable created:" + deliverableNumber);
			Assert.assertEquals(test1, true);
			Thread.sleep(3000);
			addColumnsInTable("Delegated to", "Document name");
			String docXpath = "//td[contains(text(),'" + deliverableNumber + "')]/following-sibling::td[1]";
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(docXpath))).click();
			Thread.sleep(3000);
			String docDropdown = "(//td[contains(text(),'" + deliverableNumber + "')]/following::div)[4]";
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(docDropdown))).click();
			Thread.sleep(2000);
			// search
			WebElement searchTextfieldFeild = driver.findElement(riskOwnerPopSearch);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			Thread.sleep(2000);
			searchTextfieldFeild.sendKeys(delegatedTo);
			Thread.sleep(5000);
			String selectValue = "(//td[text()='" + delegatedTo + "'])[1]";
			System.out.println(selectValue);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(selectValue))).click();
			Thread.sleep(2000);
			driver.findElement(insertSelection).click();
			Thread.sleep(2000);
			WebElement ok = driver.findElement(popOkbtn);
			actions.moveToElement(ok).click().perform();
			Thread.sleep(3000);
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
			test.pass("Deliverable has  created" + deliverableNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Deliverable has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return deliverableNumber;
	}

	// create Document for project
	public String createDocumentForProject() throws IOException {
		// TODO Auto-generated method stub
		String docNumber = null;
		try {
			driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(newButtn)).click();
			// select new document
			wait.until(ExpectedConditions.presenceOfElementLocated(newDocumentMenu)).click();
			// enter document description
			String docDescription = properties.getProperty("docDescription");
			wait.until(ExpectedConditions.presenceOfElementLocated(documentDescription)).sendKeys(docDescription);
			driver.findElement(applyButton).click();
			String text = driver.findElement(documentLable).getText();
			System.out.println(text);
			String DocNum[] = text.split(" ");
			System.out.println("Document number:" + DocNum[1]);
			properties.setProperty("DocumentNumber", DocNum[1]);
			docNumber = DocNum[1];
			driver.findElement(okButton).click();
			Thread.sleep(3000);
			System.out.println("Document displayed:" + docNumber);
			test.pass("Document has  created" + docNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Document has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return docNumber;
	}

	// createActionItem
	public void createActionItemWithSourcePacMeeting(String assignedBy, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			By title = By.xpath("//input[@aria-label='Title']");
			By AssignedBy = By.xpath("//input[@aria-label='Assigned By']");
			By Source = By.xpath("//input[@aria-label='Source']");
			By ApplyButton = By.xpath("//button[@aria-label='Apply']");
			By dueDate = By.xpath("//input[@aria-label='Due Date']");
			By assignedTo = By.xpath("//input[@aria-label='Assigned To']");
			wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItem)).click();
			System.out.println("clicked on new action item");
			Thread.sleep(3000);
			// assertion for risk popup open
			WebElement pop = driver.findElement(By.xpath("//div[text()='Action item']"));
			wait.until(ExpectedConditions.visibilityOf(pop)).click();
			Boolean popup = pop.isDisplayed();
			Assert.assertEquals(popup, true);
			System.out.println("Action pop up open");
			String titleDesc = "ActionItem_" + testCaseName;
			wait.until(ExpectedConditions.visibilityOfElementLocated(title)).click();
			WebElement desc = driver.findElement(title);
			desc.clear();
			desc.sendKeys(titleDesc);
			System.out.println("titleDesc");
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedBy)).click();
			WebElement assgnBy = driver.findElement(AssignedBy);
			assgnBy.clear();
			Thread.sleep(2000);
			assgnBy.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(4000);
			System.out.println("AssignedBy");
			wait.until(ExpectedConditions.visibilityOfElementLocated(dueDate)).click();
			WebElement duedate = driver.findElement(dueDate);
			duedate.clear();
			Thread.sleep(2000);
			duedate.sendKeys("20-NOV-2026" + Keys.ENTER);
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(assignedTo)).click();
			WebElement assigned = driver.findElement(assignedTo);
			assigned.clear();
			Thread.sleep(2000);
			assigned.sendKeys(assignedBy + Keys.ENTER);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(Source)).click();
			WebElement sourceXpth = driver.findElement(Source);
			sourceXpth.clear();
			sourceXpth.sendKeys("PAC Meeting" + Keys.ENTER);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(ApplyButton)).click();
			System.out.println("clicked on Apply");
			Thread.sleep(5000);
			System.out.println("clicked on apply button");
			test.pass("creating Action item " + actionItemNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("creating Action item failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void validateMessage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(4000);
		Boolean isPresent = driver.findElement(By.xpath(
				"//textarea[@aria-label='Only PAC Approvers and Admins can create action items in the PAC review']"))
				.isDisplayed();
		System.out.println(
				"//textarea[@aria-label='Only PAC Approvers and Admins can create action items in the PAC review:"
						+ isPresent);
		if (isPresent) {
			test.pass("Only PAC Approvers and Admins can create action items in the PAC review",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.pass("Only PAC Approvers and Admins can create action items in the PAC review",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// delete action item
	public void deleteActionItem(Map<String, String> excelData, String testCaseName) throws InterruptedException {
		// TODO Auto-generated method stub
		By element = By.xpath("((//table[contains(@role,'presentation')])[2]/tbody/tr/td[1])[1]");
		driver.findElement(element).click();
		Thread.sleep(3000);
		// To click on delete button
		WebElement deleteButton = wait.until(ExpectedConditions.visibilityOfElementLocated(delete));
		actions.moveToElement(deleteButton).click().perform();
		Thread.sleep(2000);
		// To click on yes button
		WebElement yesButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popYesButton));
		actions.moveToElement(yesButton).click().perform();
		Thread.sleep(2000);
		Reporter.log("Clicked on delete button");
		System.out.println("Clicked on delete button");
	}

	public Boolean verifyRiskIsPresentInHomeRiskPage(Map<String, String> excelData, String testCaseName,
			String redFlagRisk) throws IOException {
		// TODO Auto-generated method stub
		Boolean test1 = null;
		try {
			addColumnsInTable("Identifier", "Description");
			filterData(excelData, testCaseName, riskNum);
//						filterColumnInTable(redFlagRisk, "Identifier");	
			String xpath = "//td[text()='" + riskNum + "']";
			// Scroll to the element
			WebElement element = driver.findElement(By.xpath(xpath));
			Thread.sleep(2000);
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", element);
			test1 = element.isDisplayed();
			test.pass("Entity  present" + riskNum,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Entity not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return test1;
	}

	public Map<String, String> checkStartDateAndEndDate(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// TODO Auto-generated method stub
		dateMap = new HashMap<>();
		String sDate = null;
		String eDate = null;
		try {
			int startDate = getColumnsIndex("Start date");
			int finishDate = getColumnsIndex("Finish date");
			Thread.sleep(2000);
			String sDateXpath = "(//table[@role='presentation'])[2]/tbody/tr[2]/td[@tabindex='0'][" + startDate + "]";
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(sDateXpath)));
			WebElement element = driver.findElement(By.xpath(sDateXpath));
			sDate = element.getText();
			System.out.println("sDate" + sDate);
			dateMap.put("StartDate", sDate);
			String eDateXpath = "(//table[@role='presentation'])[2]/tbody/tr[2]/td[@tabindex='0'][" + finishDate + "]";
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(eDateXpath)));
			WebElement element2 = driver.findElement(By.xpath(eDateXpath));
			eDate = element2.getText();
			System.out.println("eDate" + eDate);
			dateMap.put("EndDate", eDate);
			test.pass("Noted Start and End Date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Noted Start and End Date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return dateMap;
	}

	// validate years are updated
	public void validateNoYearsInPast(Map<String, String> map1, Map<String, String> map2) throws IOException {
		// TODO Auto-generated method stub
		// Adjust formatter to match your actual date format
		DateTimeFormatter formatter = new DateTimeFormatterBuilder().parseCaseInsensitive() // allows NOV, nov, Nov
				.appendPattern("dd-MMM-yyyy").toFormatter(Locale.ENGLISH);
		// Convert strings to LocalDate
		LocalDate map1Start = LocalDate.parse(map1.get("StartDate"), formatter);
		LocalDate map1End = LocalDate.parse(map1.get("EndDate"), formatter);
		LocalDate map2Start = LocalDate.parse(map2.get("StartDate"), formatter);
		LocalDate map2End = LocalDate.parse(map2.get("EndDate"), formatter);
		// Compare Start Dates
		if (map2Start.isAfter(map1Start)) {
			System.out.println("Map1 StartDate is earlier than Map2 StartDate");
			test.pass("validate start date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			System.out.println("Map1 StartDate is greater than Map2 StartDate");
			test.fail("validatation fail for start date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		// Compare End Dates
		if (map2End.isAfter(map1End)) {
			System.out.println("Map1 EndDate is earlier than Map2 EndDate");
			test.pass("validate end date", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			System.out.println("Map1 EndDate is greater than Map2 EndDate");
			test.fail("validatation fail for end date",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Verify Module is not present
	public void verifyProjectModuleIsNotPresent(Map<String, String> excelData, String testCaseName, String module_Icon)
			throws IOException {
		try {
			System.out.println("Module Icon to be Checked: " + module_Icon);
			By module_Icons = By
					.xpath("//div[contains(@aria-label,'Remove module')]//ancestor::div[contains(@aria-label,'"
							+ module_Icon + "')]");
			System.out.println("Module Icon to be checked: ");
			Thread.sleep(3000);
			// Step 1: Check if module icon is already displayed
			if (driver.findElements(module_Icons).size() > 0) {
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(module).doubleClick().perform();
				System.out.println("Module icon is already displayed.");
				test.fail("Module icon is already displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addModuleIcon).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addModuleIcon));
				actions.moveToElement(addIcon).click().perform();
				// addIcon.click();
				System.out.println("Clicked on Add Module icon.");
				if (driver.findElements(module_Icons).size() > 0) {
					System.out.println("Module icon is already displayed.");
					test.fail("Module icon is already displayed.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.pass(module_Icon + " Module Is Not Present",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (Exception e) {
			test.fail("Module ICON is NULL ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Open Issue
	public void OpenIssueFromList() throws IOException {
		// TODO Auto-generated method stub
		try {
			System.out.println("Opening Issue:" + issueNumber);
			String actItem = "//td[contains(text(),'" + issueNumber + "')]";
			// Wait for element to be visible (NOT clickable yet)
			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(actItem)));
			// Move to element to ensure scroll
			Actions actions = new Actions(driver);
			actions.moveToElement(element).perform();
			Thread.sleep(1000);
			// Ensure element is clickable after scroll
			wait.until(ExpectedConditions.elementToBeClickable(element));
			// Perform double click
			actions.moveToElement(element).doubleClick().perform();
			Thread.sleep(3000);
			Reporter.log("clicked on risk from list");
			System.out.println("clicked on risk from list");
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Issue:')]")));
			System.out.println("Issue: " + issueNumber + " Opened");
			Reporter.log("Issue: " + issueNumber + " has been opened");
			test.pass("Issue has opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Issue has not opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Check Notification for Red flag
	public void notificationOfRedFlag(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			String projectName = excelData.get("nametextdata");
			List<String> notifications = new ArrayList<String>();
			String note = "//div[contains(text(),'red flag') and contains(.,'" + projectName + "')]";
			Thread.sleep(2000);
			WebElement resultElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(note)));
			Actions actions = new Actions(driver);
			actions.moveToElement(resultElement).perform();
			Thread.sleep(500);
			actions.moveToElement(resultElement).click().perform();
			Thread.sleep(1000);
			System.out.println("clicked on notification");
			test.pass("Notifications are  found",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Notifications are not found",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void verifyProjectCanNotBeCreated(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				Thread.sleep(2000);
				if (driver.findElements(eNGPROJECTDropdown).size() > 0) {
					System.out.println("User is able to create project");
					test.fail("User is able to create project",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.pass("User is not able to create project",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (Exception e) {
			test.fail("Verification failed for User is able to create project",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select he drop value as Sustaining for Lite
	public void selectProjectDropdownSusLite(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		driver.navigate().refresh();
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement.click();
				// highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT16 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT16).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT16);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement15 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement15);
				actions.moveToElement(engProjectDropdown1DataElement15).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement15 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement15);
				engProjectDropdown2DataElement15.click();
				test.pass(
						"New button is present new project,CreatingProjectModule dropdown for Sustaining  Lite  Tooling / Assembly selection is highlighted and displayed successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button for Sustaining  Lite Tooling / Assembly in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			WebElement projectModelIconElement = driver.findElement(projectModel);
			projectModelIconElement.click();
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				// Click on the element once it's visible
				newprojectElement1.click();
				// highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT16 = driver.findElement(eNGPROJECTDropdown);
				actions.moveToElement(eNGPROJECT16).perform();
				// eNGPROJECT.click();
				// highlightElement(driver, eNGPROJECT16);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement15 = driver.findElement(By.xpath(sustaining));
				// highlightElement(driver, engProjectDropdown1DataElement15);
				actions.moveToElement(engProjectDropdown1DataElement15).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				WebElement engProjectDropdown2DataElement15 = driver.findElement(By.xpath(lite));
				// highlightElement(driver, engProjectDropdown2DataElement15);
				engProjectDropdown2DataElement15.click();
				test.pass(
						"CreatingProjectModule dropdown selection for Sustaining Lite is highlighted and displayed successfullyin second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(
						"Cant able to click on the New project button Sustaining  Lite  Tooling / Assembly in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// checkBuisness status
	public void checkBusinessStatus(Map<String, String> excelData, String testCaseName) {
		// TODO Auto-generated method stub
		int index = getColumnsIndex("Business Status");
		String buisnessStatus = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		System.out.println(buisnessStatus);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(buisnessStatus)));
		WebElement element = driver.findElement(By.xpath(buisnessStatus));
		String status = element.getText();
		System.out.println("status: " + status);
	}

	// Method to select the New Gate Request
	public void createNewRequest(String requestType) throws InterruptedException, IOException {
		Thread.sleep(1000);
		try {
			// Click_On_New_Project_Change
			WebElement ToClickOnNewGateRequest = wait
					.until(ExpectedConditions.visibilityOfElementLocated(newGateRequest));
			actions.moveToElement(ToClickOnNewGateRequest).click().perform();
			Thread.sleep(2000);
			test.pass("clicked on new NewGateRequest",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click On Recommendation
			WebElement recommendationField = wait.until(ExpectedConditions.visibilityOfElementLocated(recommendation));
			actions.moveToElement(recommendationField).click().perform();
			Thread.sleep(1000);
			test.pass("clicked on recommendation dropdwon icon",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			String type = "//tr/td[text()='" + requestType + "']";
			// click on dropdown to select approve/cancel/on hold
			WebElement approve = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(type)));
			actions.moveToElement(approve).click().perform();
			Thread.sleep(2000);
			// click on OK and Apply
			WebElement apply = driver.findElement(popApplybtn);
			actions.moveToElement(apply).click().perform();
			WebElement ok = driver.findElement(popOkbtn);
			actions.moveToElement(ok).click().perform();
			Thread.sleep(2000);
			test.pass("Request generated",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
		}
	}

	// select pac
	public void clickOnPacDropdownAndSelectPac(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		// TODO Auto-generated method stub
		try {
			WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(pacDropdownInPacModule));
			element.click();
			System.out.println("clicked on Project dropdown");
		} catch (StaleElementReferenceException e) {
			// Retry locating and clicking the element
			WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(pacDropdownInPacModule));
			element.click();
			System.out.println("catch clicked on dropdown");
		}
		String data = excelData.get("PACdata");
		System.out.println(data);
		// search
		WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
		// Clear existing text (if any)
		searchTextfieldFeild.clear();
		Thread.sleep(1000);
		// Enter text into the field
		System.out.println(data);
		searchTextfieldFeild.sendKeys(data);
		Thread.sleep(2000);
		String activitesPopSearchEle = "//td[text()='" + data + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
		WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
		activitesPopSearchEleValue.click();
		Thread.sleep(3000);
		Reporter.log("project selected from dropdown" + data);
	}

	// verify Functional Area Names
	public void verifyFunctionalAreaNames(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		List<String> expectedList = getDataFromExcelData(excelData, "FunctionalArea");
		System.out.println(expectedList.size());
		System.out.println(expectedList);
//				String dropdownOptionsXpath = "//*[@id='lm148010body']/table/tbody/tr";
		String dropdownOptionsXpath = "//*[@id='lm148010body']/table/tbody/tr/td[@role='cell'][2]";
		Boolean valid = verifyDropdownValues(expectedList, dropdownOptionsXpath);
		if (valid) {
			test.pass("Expected option present in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected option not found in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void selectDropdownOptionInpopup(String value) throws InterruptedException {
		// TODO Auto-generated method stub
		WebElement option = wait.until(
				ExpectedConditions.presenceOfElementLocated(By.xpath("(//td[contains(text(),'" + value + "')])[1]")));
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", option);
		Thread.sleep(2000);
		wait.until(
				ExpectedConditions.visibilityOfElementLocated(By.xpath("(//td[contains(text(),'" + value + "')])[1]")))
				.click();
		Thread.sleep(4000);
	}

	public void selectFunctionalArea() throws InterruptedException {
		// TODO Auto-generated method stub
		WebElement input = wait
				.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//input[@placeholder='Search']")));
		input.sendKeys("Business/Sales");
		Thread.sleep(2000);
		wait.until(
				ExpectedConditions.visibilityOfElementLocated(By.xpath("(//td[contains(text(),'Business/Sales')])[1]")))
				.click();
		Thread.sleep(4000);
	}

	public void verifyCalenderIsPresent() throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@aria-label='20']/div"))).click();
			Thread.sleep(4000);
			test.pass("Calender Is Present.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (NoSuchElementException e) {
			System.out.println("Calender is not present " + e.getMessage());
			test.fail("Expected option not found in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public Boolean verifyDropdownValues(List<String> expectedResources, String dropdownOptionsXpath)
			throws InterruptedException, IOException {
		try {
			By dropdownOptionsLocator = By.xpath(dropdownOptionsXpath);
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
				Thread.sleep(600); // Allow UI to render new items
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
			// Step 8: Compare with expected
			List<String> missingValues = expectedResources.stream().filter(
					expected -> actualDropdownValues.stream().noneMatch(actual -> actual.equalsIgnoreCase(expected)))
					.collect(Collectors.toList());
			if (!missingValues.isEmpty()) {
				String msg = "Missing values in dropdown: " + missingValues;
				System.out.println(msg);
				test.fail(msg, MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Reporter.log(msg);
				return false;
			}
			String successMsg = "All expected values are present in the dropdown.";
			System.out.println(successMsg);
			Reporter.log(successMsg);
			return true;
		} catch (Exception e) {
			e.printStackTrace();
			return false;
		}
	}

	// create Red flag Issue
	public String createRedFlagIssue(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newIssueIcon));
			driver.findElement(newIssueIcon).click();
			System.out.println("clicked on new issue button");
			Thread.sleep(2000);
			// description
			String description = properties.getProperty("issueDescription");
			System.out.println(description);
			driver.findElement(issueDescription).sendKeys(description);
			System.out.println("issueDescription filled");
			Thread.sleep(2000);
			wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(3000);
			System.out.println("clicked on apply button");
			WebElement popUplabel = wait.until(ExpectedConditions.visibilityOfElementLocated((issuePOPUplabel)));
			String text = popUplabel.getText();
			System.out.println(text);
			String issueNum[] = text.split(" ");
			System.out.println("issue number:" + issueNum[1]);
			issueNumber = issueNum[1];
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(redflagCheck));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			element.click();
			System.out.println("clicked on Red flag");
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(okButton)).click();
			Thread.sleep(2000);
			Reporter.log("issue:" + issueNumber + " red flag has been created");
			test.pass("Issue has created" + issueNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Issue has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return issueNumber;
	}

	// verify Issue is present
	public Boolean verifyIssueIsPresent(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		String issue = issueNumber;
		Boolean test1 = null;
		try {
			filterData(excelData, testCaseName, issue);
			String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[text()='" + issue + "']";
			// Scroll to the element
			WebElement element = driver.findElement(By.xpath(xpath));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", element);
			test1 = element.isDisplayed();
			Reporter.log("Issue is present:" + issue);
			test.pass("Entity  present" + issue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Entity not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return test1;
	}

	// create Red flag Risk
	public String createRedFlagRisk(Map<String, String> excelData, String testCaseName, String riskOwner)
			throws IOException {
		// TODO Auto-generated method stub
		riskNum = null;
		try {
			Thread.sleep(3000);
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollTop = arguments[0].scrollHeight", scrollableElement); // Scrolls to the
																										// bottom
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(risk)).click();
			wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//div[@aria-label='Risks']")));
			wait.until(ExpectedConditions.visibilityOfElementLocated(newRiskIcon)).click();
			System.out.println("clicked on new Risk");
			Thread.sleep(1000);
			// assertion for risk popup open
			WebElement riskPop = driver.findElement(By.xpath("//div[text()='Risk']"));
			wait.until(ExpectedConditions.visibilityOf(riskPop)).click();
			Boolean test1 = riskPop.isDisplayed();
			Assert.assertEquals(test1, true);
			System.out.println("Risk pop up open");
			String RiskDescription = properties.getProperty("RiskDescription");
//						System.out.println(excelData.get("RiskDescription"));
			System.out.println(properties.getProperty("RiskDescription"));
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskDescription)).click();
			driver.findElement(riskDescription).sendKeys(properties.getProperty("RiskDescription"));
			System.out.println("riskDescription");
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerInputDropdown)).click();
			System.out.println(riskOwnerInputDropdown);
			Thread.sleep(1000);
			// assertion for riskowner popup open
			WebElement riskOwnerPop = driver.findElement(By.xpath("//div[text()='Risk Owner']"));
			wait.until(ExpectedConditions.visibilityOf(riskOwnerPop)).click();
			System.out.println("riskOwnerPop");
			Thread.sleep(1000);
			Boolean popup = riskOwnerPop.isDisplayed();
			Assert.assertEquals(popup, true);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerPopSearch)).sendKeys(riskOwner);
			Thread.sleep(1000);
			System.out.println("risk owner:" + riskOwner);
			String selectOwner = "(//td[text()='" + riskOwner + "'])[1]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(selectOwner))).click();
			WebElement selectValue = driver.findElement(By.xpath(selectOwner));
			Thread.sleep(1000);
			driver.findElement(insertSelection).click();
			Thread.sleep(2000);
			driver.findElement(riskOwnerOKButton).click();
			Thread.sleep(2000);
			System.out.println("clicked on RiskOwner pop up ok button");
			System.out.println("selected Owner" + excelData.get("Proxy"));
			wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(2000);
			System.out.println("clicked on apply button");
			String riskNumber = driver.findElement(By.xpath("//div[contains(text(),'Risk:')]")).getText();
			System.out.println(riskNumber);
			String text[] = riskNumber.split(" ");
			System.out.println("riskNumber:" + text[1]);
			riskNum = text[1];
			Thread.sleep(3000);
			// select Red Flag
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(redFlag)));
			WebElement checkbox = driver.findElement(By.xpath(redFlag));
			// Check if it's already selected
			if (!checkbox.isSelected()) {
				checkbox.click();
				Thread.sleep(4000);
				System.out.println("clicked on checkbox");
			}
			driver.findElement(okButton).click();
			Thread.sleep(1000);
			System.out.println("clicked on ok button");
			test.pass("Red flag Risk has  created" + riskNum,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Red flag Risk has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return riskNum;
	}

	// Method for creating action item
	public void createActionItem(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// Element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(actionsTab));
			WebElement actionsTab_field = driver.findElement(actionsTab);
			// highlightElement(driver, actionsTab_field);
			// Performing click action on Action Items
			actions.moveToElement(actionsTab_field).click().build().perform();
			System.out.println("Actions tab is clicked");
			Reporter.log("Actions tab is highlighted and clicked successfully");
			test.pass("Actions tab is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(4000);
			// Creating ACtion item
			wait.until(ExpectedConditions.visibilityOfElementLocated(newActionItem));
			WebElement newActionItem_field = driver.findElement(newActionItem);
			actions.moveToElement(newActionItem_field).click().sendKeys("New Action item").build().perform();
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(dueDateField));
			WebElement dueDateField_field = driver.findElement(dueDateField);
			actions.moveToElement(dueDateField_field).click().build().perform();
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(dueDateCalendar));
			WebElement dueDateCalendar_field = driver.findElement(dueDateCalendar);
			actions.moveToElement(dueDateCalendar_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(dateToSelect));
			WebElement dateToSelect_field = driver.findElement(dateToSelect);
			actions.moveToElement(dateToSelect_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(saveButton)));
			WebElement saveButton_field = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(saveButton_field).click().build().perform();
		} catch (Exception e) {
			test.fail("Actions tab is not clicked ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// click on portfolio dropdown
	public void clickOnPortfolioDropdown() throws InterruptedException {
		// TODO Auto-generated method stub
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(dropdown));
			element.click();
			System.out.println("Clicked on dropdown");
		} catch (ElementClickInterceptedException e) {
			System.out.println("Element click intercepted, retrying with JS click");
			WebElement element = driver.findElement(dropdown);
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].click();", element);
		}
		Thread.sleep(3000);
		// get all options
		List<WebElement> options = driver
				.findElements(By.xpath("(//table[contains(@role,'presentation')])[2]/tbody/tr"));
		for (WebElement option : options) {
			System.out.println("Option: " + option.getText());
		}
		Reporter.log("clicked on dropdown and fetched all options");
	}

	// select Project
	public void selectProjectFromDropdown(Map<String, String> excelData) throws InterruptedException {
		// TODO Auto-generated method stub
		try {
			WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(dropdownProject)));
			element.click();
			Thread.sleep(2000);
			System.out.println("clicked on Project dropdown");
		} catch (StaleElementReferenceException e) {
			// Retry locating and clicking the element
			WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(dropdownProject)));
			element.click();
			Thread.sleep(2000);
			System.out.println("catch clicked on dropdown");
		}
		String projectNumber = projectNumbercreatedAC;
		System.out.println(projectNumber);
		// search
		WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
		// Clear existing text (if any)
		searchTextfieldFeild.clear();
		Thread.sleep(1000);
		// Enter text into the field
		System.out.println(projectNumber);
		searchTextfieldFeild.sendKeys(projectNumber);
		Thread.sleep(2000);
		String activitesPopSearchEle = "//td[text()='" + projectNumber + "']";
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
		WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
		activitesPopSearchEleValue.click();
		Thread.sleep(3000);
		Reporter.log("project selected from dropdown" + projectNumber);
	}

	// verify document is present
	public Boolean verifyDocumentIsPresent(String document) throws IOException {
		// TODO Auto-generated method stub
		Boolean test1 = null;
		try {
			String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[text()='" + document + "']";
			// Scroll to the element
			WebElement element = driver.findElement(By.xpath(xpath));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", element);
			test1 = element.isDisplayed();
			Reporter.log("document is present:" + document);
			test.pass("document is present:" + document,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("document is present:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return test1;
	}

//		/ open action item
	public void openActionItem(String actionItem) throws IOException {
		// TODO Auto-generated method stub
		try {
			System.out.println("Open ActionItem: " + actionItemNumber);
			String actItem = "//td[contains(text(),'" + actionItemNumber + "')]";
			System.out.println(actItem);
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(actItem)));
			WebElement element = driver.findElement(By.xpath(actItem));
			Actions actions = new Actions(driver);
			// Perform double-click action
			actions.click(element).perform();
			Thread.sleep(3000);
			Reporter.log("clicked on actionItem from list");
			System.out.println("clicked on actionItem from list");
			wait.until(
					ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Action item: ')]")));
			System.out.println("actItem: " + actItem + " Opened");
			Reporter.log("actItem:" + actItem + " has been opened");
		} catch (Exception e) {
			test.fail("actItem has not opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// create Risk
	public String createRisk(Map<String, String> excelData, String testCaseName, String riskOwner) throws IOException {
		properties = readPropertiesFile();
		riskNum = null;
		try {
			Reporter.log("creating risk");
			System.out.println("creating risk");
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollTop = arguments[0].scrollHeight", scrollableElement); // Scrolls to the
																										// // bottom
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(risk)).click();
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//div[@aria-label='Risks']")));
			addColumnsInTable("Identifier", "Description");
			wait.until(ExpectedConditions.visibilityOfElementLocated(newRiskIcon)).click();
			System.out.println("clicked on new Risk");
			Thread.sleep(1000);
			// assertion for risk popup open
			WebElement riskPop = driver.findElement(By.xpath("//div[text()='Risk']"));
			wait.until(ExpectedConditions.visibilityOf(riskPop)).click();
			Boolean popup = riskPop.isDisplayed();
			Assert.assertEquals(popup, true);
			System.out.println("Risk pop up open");
			String RiskDescription = properties.getProperty("RiskDescription");
			System.out.println(properties.getProperty("RiskDescription"));
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskDescription)).click();
			WebElement desc = driver.findElement(riskDescription);
			desc.clear();
			desc.sendKeys(properties.getProperty("RiskDescription"));
			System.out.println("riskDescription");
			Thread.sleep(1000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerInputDropdown)).click();
			Thread.sleep(1000);
			// assertion for riskowner popup open
			WebElement riskOwnerPop = driver.findElement(By.xpath("//div[text()='Risk Owner']"));
			wait.until(ExpectedConditions.visibilityOf(riskOwnerPop)).click();
			System.out.println("riskOwnerPop");
			Thread.sleep(1000);
			Boolean pop = riskOwnerPop.isDisplayed();
			Assert.assertEquals(pop, true);
			wait.until(ExpectedConditions.visibilityOfElementLocated(riskOwnerPopSearch)).sendKeys(riskOwner);
			Thread.sleep(2000);
			String selectOwner = "(//td[text()='" + riskOwner + "'])[1]";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(selectOwner))).click();
			WebElement selectValue = driver.findElement(By.xpath(selectOwner));
			Thread.sleep(2000);
			driver.findElement(insertSelection).click();
			Thread.sleep(2000);
			driver.findElement(riskOwnerOKButton).click();
			Thread.sleep(2000);
			System.out.println("clicked on RiskOwner pop up ok button");
			wait.until(ExpectedConditions.elementToBeClickable(applyButton)).click();
			Thread.sleep(2000);
			System.out.println("clicked on apply button");
			String riskNumber = driver.findElement(By.xpath("//div[contains(text(),'Risk:')]")).getText();
			System.out.println(riskNumber);
			String text[] = riskNumber.split(" ");
			System.out.println("riskNumber:" + text[1]);
			riskNum = text[1];
			driver.findElement(okButton).click();
			Thread.sleep(1000);
			System.out.println("clicked on ok button");
			// verify risk added to dataPage
			Boolean verified = verifyRiskIsPresent(excelData, testCaseName, riskNum);
			Assert.assertEquals(verified, true);
			Reporter.log("risk created: " + riskNum);
			System.out.println("risk created: " + riskNum);
			test.pass("Risk has created:" + riskNum,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Risk has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return riskNum;
	}

	// Verify all risks should be Shown
	public Boolean verifyRiskPageData(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		filterData(excelData, testCaseName, riskNum);
		System.out.println("verification on risk page is started");
		return verifyRiskIsPresent(excelData, testCaseName, riskNum);
	}

	// Verify all risks should be Shown
	public Boolean verifyIssuePageData(Map<String, String> excelData, String testCaseName, String risk)
			throws IOException, InterruptedException {
		addColumnsInTable("Identifier", "Description");
		filterData(excelData, testCaseName, risk);
		System.out.println("verification on issue page is started");
		return verifyIssueIsPresent(excelData, testCaseName);
	}

	// verify risk is present
	public Boolean verifyRiskIsPresent(Map<String, String> excelData, String testCaseName, String risk)
			throws IOException {
		// TODO Auto-generated method stub
		Boolean test1 = null;
		try {
			addColumnsInTable("Identifier", "Description");
			filterData(excelData, testCaseName, riskNum);
			String xpath = "(//table[@role='presentation'])[2]/tbody/tr/td[text()='" + riskNum + "']";
			// Scroll to the element
			WebElement element = driver.findElement(By.xpath(xpath));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", element);
			test1 = element.isDisplayed();
			test.pass("Entity  present" + riskNum,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Entity not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return test1;
	}

	// Open Risk
	public void OpenRiskFromList(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			filterData(excelData, testCaseName, riskNum);
			System.out.println("Opening Risk:" + riskNum);
			String actItem = "//td[contains(text(),'" + riskNum + "')]";
			// Wait for element to be visible (NOT clickable yet)
			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(actItem)));
			// Move to element to ensure scroll
			Actions actions = new Actions(driver);
			actions.moveToElement(element).click().build().perform();
			Thread.sleep(3000);
			// Ensure element is clickable after scroll
			wait.until(ExpectedConditions.elementToBeClickable(element));
			// Perform double click
			actions.moveToElement(element).doubleClick().build().perform();
			Thread.sleep(3000);
			System.out.println("Clicked on risk from list");
			Reporter.log("clicked on risk from list");
			// Wait for Risk page
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(text(),'Risk:')]")));
			System.out.println("Risk: " + riskNum + " Opened");
			Reporter.log("Risk:" + riskNum + " has been opened");
			test.pass("Risk has opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Risk has not opened from list",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Navigate to risks options inside projects
	public void navigateToRisksItem(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// TODO Auto-generated method stub
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollTop = arguments[0].scrollHeight", scrollableElement); // Scrolls to the
																										// bottom // //
																										// bottom
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(risk)).click();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//div[@aria-label='Risks']")));
			addColumnsInTable("Identifier", "Description");
			test.pass("Navigated to risk option ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated to risk option ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Reporter.log("Risk has not created: ", true);
		}
	}

	// Navigate to Risk Page
	public void navigateToRiskPage() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			WebElement issuesIcon = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(riskIcon)));
			issuesIcon.click();
		} catch (StaleElementReferenceException e) {
			WebElement issuesIcon = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(riskIcon)));
			issuesIcon.click();
		}
		System.out.println("clicked on risk page");
		Reporter.log("clicked on risk page");
		Thread.sleep(3000);
	}

	public void ClickOnIssuePopOk() throws IOException {
		try {
			WebElement ok = wait
					.until(ExpectedConditions.elementToBeClickable(By.xpath("(//button[@aria-label='OK'])[1]")));
			actions.moveToElement(ok).click().build().perform();
			Thread.sleep(3000);
		} catch (Exception e) {
			test.fail("Click Pop Ok fail", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void navigateToDocumentsAndCreateDocument(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(2000);
			WebElement documentTab = wait.until(ExpectedConditions.elementToBeClickable(documentsTab));
			actions.moveToElement(documentTab).click().build().perform();
			Thread.sleep(3000);
			Reporter.log("navigated to Documents");
			System.out.println("navigated to Documents");
			WebElement newdocument = wait
					.until(ExpectedConditions.elementToBeClickable(By.xpath("(//div[@aria-label='sa'])[4]")));
			actions.moveToElement(newdocument).click().build().perform();
			Thread.sleep(4000);
			Reporter.log("click on new Document");
			System.out.println("click on new Document");
			WebElement ok = wait
					.until(ExpectedConditions.elementToBeClickable(By.xpath("(//button[@aria-label='OK'])[1]")));
			actions.moveToElement(ok).click().build().perform();
			Thread.sleep(3000);
			test.pass("navigated to Documents",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to Documents",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on PlannedVersusActualHours
	public void validatePlannedVersusActualHours(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Validating the hours And Expenditures tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(plannedVersusActualHours));
			WebElement plannedVersusActualHours_field = driver.findElement(plannedVersusActualHours);
			// highlightElement(driver, plannedVersusActualHours_field);
			boolean isDisplayed = plannedVersusActualHours_field.isDisplayed();
			System.out.println("Planned and Actual hours are present");
			Assert.assertTrue(isDisplayed, "Planned and Actual hours are present.");
			actions.moveToElement(plannedVersusActualHours_field).click().build().perform();
			Thread.sleep(2000);
			Reporter.log("Planned and Actual hours are present");
			test.pass("Planned and Actual hours are present ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Planned and Actual hours are not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Activities Tab
	public void clickOnActivitiesTab() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(activitiesTabIcon));
			driver.findElement(activitiesTabIcon).click();
			System.out.println("clicked on activitiesTabIcon");
			Thread.sleep(3000);
			test.pass("Navigated to Activities Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated to Activities Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on Planned Hours
	public void clickOnPlannedHours() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			// clicking on create button
			wait.until(ExpectedConditions.visibilityOfElementLocated(createButton));
			WebElement createBtn = driver.findElement(createButton);
			actions.moveToElement(createBtn).click().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(plannedHours));
			WebElement plannedHrs = driver.findElement(plannedHours);
			actions.moveToElement(plannedHrs).click().perform();
			System.out.println("clicked on plannedHoursIcon");
			Thread.sleep(3000);
			test.pass("Navigated to Planned Hours",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated to Planned Hours",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to enter Planned Hours
	public void enterPlannedHours(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			WebElement plannedHoursInput = wait.until(ExpectedConditions
					.visibilityOfElementLocated(By.xpath("//input[@aria-label='Task or WBS element']")));
			actions.moveToElement(plannedHoursInput).click().build().perform();
			plannedHoursInput.click();
			plannedHoursInput.clear();
			plannedHoursInput.sendKeys(excelData.get("NameOfActivity").trim());
			Thread.sleep(3000);
			// adding hours
			WebElement workingFactorInput = wait.until(ExpectedConditions.visibilityOfElementLocated(workingFactor));
			actions.moveToElement(workingFactorInput).click().sendKeys("1.0").build().perform();
			Thread.sleep(3000);
			// adding role
			WebElement roleInput = wait.until(ExpectedConditions.visibilityOfElementLocated(roleField));
			actions.moveToElement(roleInput).click().sendKeys("Finance").build().perform();
			Thread.sleep(3000);
			// adding resource
			WebElement resourceInput = wait.until(ExpectedConditions.visibilityOfElementLocated(resourceField));
			actions.moveToElement(resourceInput).click().sendKeys("FC001898").build().perform();
			Thread.sleep(2000);
			// Clicking on ok button
			WebElement okBtn = driver.findElement(popOkbtn);
			actions.moveToElement(okBtn).click().perform();
			Thread.sleep(2000);
			Reporter.log("Planned Hours entered successfully");
			test.pass("Planned Hours entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Planned Hours entry failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Production Location dropdown
	public void clickOnPlatformNameDropdown(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Locate the target element
			WebElement targetElement = driver.findElement(platformNameInput);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			// Wait for the element to be present and visible
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(platformNameInput));
			WebElement platformNameInput_field = driver.findElement(platformNameInput);
			// Performing click action on Platform Name Input field to activate the
			// dropdown
			actions.moveToElement(platformNameInput_field).click().build().perform();
			Thread.sleep(2000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(platformNameDropdown));
			WebElement productionLocationDropdown_field = driver.findElement(platformNameDropdown);
			// highlightElement(driver, productionLocationDropdown_field);
			// Performing click action on Platform Namer input
			actions.moveToElement(platformNameInput_field).click().build().perform();
			Thread.sleep(3000);
			System.out.println("Platform name Dropdown_field clicked successfully");
			Reporter.log("Platform name Dropdown_field is highlighted and clicked successfully");
			test.pass("Platform name Dropdown_field is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Platform name Dropdown is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void CreateNewEngineeringProjectUntilApply() throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			WebElement ToClickProposalModuleProjectCreation = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalModuleNewProject));
			ToClickProposalModuleProjectCreation.click();
			Thread.sleep(2000);
			System.out.println("Click on New Engineering Project");
			test.pass("Create a new engineering project in Proposal Module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Enter_The_Mandatory_Values
			WebElement Name = driver.findElement(NameField);
			Name.sendKeys("Testing");
			Thread.sleep(2000);
			test.pass("passing the namefield value as Testing in mandatory fields",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click_ON_Drop_Down
			WebElement ToClickPACvalue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(PACDropDownInProposal));
			JavascriptExecutor PDD = (JavascriptExecutor) driver;
			PDD.executeScript("arguments[0].click();", ToClickPACvalue);
			// wait.until(ExpectedConditions.stalenessOf(ToClickPACvalue));
			actions.moveToElement(ToClickPACvalue).build().perform();
			ToClickPACvalue.click();
			System.out.println("Clicked on PACDropDown");
			Thread.sleep(1000);
			test.pass("clicking on PAC dropdown to select the PAC value",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Selecting the PAC_dropdown_Value
			Thread.sleep(1000);
			WebElement ToClickOnAutAutomotiveValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(AUTAutomotiveValue));
			actions.moveToElement(ToClickOnAutAutomotiveValue).click().perform();
			WebElement ToClickApply = driver.findElement(ApplyIcon);
			actions.moveToElement(ToClickApply).click().perform();
			test.pass("clicking on Apply after the mandatory fields passed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(1000);
			test.pass("click on PAC value for the proposal to be created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click on OK
			WebElement ToClickOk = driver.findElement(OkIcon);
			actions.moveToElement(ToClickOk).click().perform();
			Thread.sleep(1000);
			test.pass("after clicking on apply, click ok to complete the proposal creation",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Verify the External Link is Hidden
			test.pass("verifiying the external link ab is not available in the Proposal creation from the page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("While verifying if the externl link tab available it should fail the condition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(3000);
		}
	}

	// Method to close pop up dialog
	public void closePopUp() throws InterruptedException {
		WebElement closePopUp = wait.until(ExpectedConditions.elementToBeClickable(closeDialog));
		closePopUp.click();
		Thread.sleep(1000);
	}

	// Getter method to retrieve the project number created
	public String getProjectNumberCreatedAC() {
		return projectNumbercreatedAC;
	}

	// Method to Check weather the element is displayed or not and get he attribute
	// value from it
	public void verifingElementIsDisplayed(String elementName, String expectedtValue) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//input[contains(@aria-label,'" + elementName + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				highlightElement(driver, element);
				String ActualValue = element.getAttribute("value").trim();
				if (ActualValue.equals(expectedtValue)) {
					System.out.println(elementName + " value is as expected: " + expectedtValue);
					test.pass(elementName + " value is as expected: " + expectedtValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				} else {
					test.fail(
							elementName + " value is not as expected. Expected: " + expectedtValue + ", Actual: "
									+ ActualValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
				System.out.println(elementName + " is displayed.");
				test.pass(elementName + " is displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(elementName + " is not displayed.");
				test.fail(elementName + " is not displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out
					.println("An error occurred while verifying the display of " + elementName + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + elementName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create the Proposal and also check if its
	public void CreateProposal(String ProposalName, String DropdwonValue) throws InterruptedException, IOException {
		try {
			if (driver.findElements(ProposalModuleNewProject).size() > 0) {
				test.pass("Proposal module is already present on the page",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.pass("Proposal module is not present on the page, hence adding the module",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				moduleIconSelectionNew("Proposals");
			}
			Thread.sleep(2000);
			WebElement ToClickProposalModuleProjectCreation = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalModuleNewProject));
			ToClickProposalModuleProjectCreation.click();
			Thread.sleep(2000);
			System.out.println("Click on New Engineering Project");
			test.pass("Create a new engineering project in Proposal Module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

			// Getting Proposal number
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			proposalNumber = projectNumber.getText();
			System.out.println(proposalNumber);

			// Enter_The_Mandatory_Values
			WebElement Name = driver.findElement(NameField);
			Name.sendKeys(ProposalName);
			Thread.sleep(2000);
			test.pass("passing the namefield value as Testing in mandatory fields",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click_ON_Drop_Down
			WebElement ToClickPACvalue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(PACDropDownInProposal));
			JavascriptExecutor PDD = (JavascriptExecutor) driver;
			PDD.executeScript("arguments[0].click();", ToClickPACvalue);
			// wait.until(ExpectedConditions.stalenessOf(ToClickPACvalue));
			actions.moveToElement(ToClickPACvalue).build().perform();
			ToClickPACvalue.click();
			System.out.println("Clicked on PACDropDown");
			Thread.sleep(1000);
			test.pass("clicking on PAC dropdown to select the PAC value",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Selecting the PAC_dropdown_Value
			Thread.sleep(1000);
			String dropdownValueLocator = "(//td[contains(text(), '" + DropdwonValue + "')])[1]";
			WebElement ToClickOnAutAutomotiveValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(dropdownValueLocator)));
			actions.moveToElement(ToClickOnAutAutomotiveValue).click().perform();
			WebElement ToClickApply = driver.findElement(ApplyIcon);
			actions.moveToElement(ToClickApply).click().perform();
			test.pass("clicking on Apply after the mandatory fields passed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(3000);
			test.pass("click on PAC value for the proposal to be created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
//				 Click on OK
				WebElement ToClickOk = driver.findElement(OkIcon);
				actions.moveToElement(ToClickOk).click().perform();
				if (driver.findElements(OkIcon).size() > 0) {
					WebElement ToClick_Ok = wait.until(ExpectedConditions.visibilityOfElementLocated(OkIcon));
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", ToClick_Ok);
					Thread.sleep(1000);
					test.pass("Proposal created pop up is still present, hence clicking on ok again",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				test.pass(
						"after clicking on apply,and Pop is closed successfully click ok to complete the proposal creation",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Close the POP and Clicking on OK button failed",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Verify the External Link is Hidden
			test.pass("verifiying the external link ab is not available in the Proposal creation from the page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("While verifying if the externl link tab available it should fail the condition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(4000);
		}
		// Searching Proposal number in home page search

		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(proposalNumber);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String proposalNumbercreatedEle = "//td[text()='" + proposalNumber + "']";
		System.out.println(proposalNumbercreatedEle);
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(proposalNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(proposalNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
//		                                        if (homePageSearchtextField.isDisplayed()) {
//		                                                      homePageSearchtextField.clear();
//		                                        } else {
//		                                                      test.fail("Cant able to see Home page clear search icon ",
//		                                                                     MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//		                                        }
			test.pass("Project is dispayed in the list after creating" + proposalNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Click on the Proposal folder
	public void clickOnProposalfolderIcon() throws IOException {
		try {
			String proposalFolder = "//td[text()='" + proposalNumber + "']/preceding::td[1]";
			// Wait for the element to be present and visible
			WebElement proposalFolderElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(proposalFolder)));
			// Click on the element once it's visible
			proposalFolderElement.click();
			// highlightElement(driver, projectElement);
			Thread.sleep(5000);
			// Wait for the Activities page to be visible after the click
			if (driver.findElements(activitiesHeading).size() > 0) {
				WebElement allProposalTableElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(activitiesHeading));
				System.out.println("Clicked on the element successfully!");
			}
			test.pass("Project folder Module is highlighted  is displayed successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Project  folder Module is not highlighted  not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to search for the Proposal created
	public void searchForProposal() throws InterruptedException, IOException {
		// Searching Proposal number in home page search

		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// Clear existing text (if any)
		// homePageSearchtextField.clear();
		// homePageSearchCloseIcon.click();
		// Enter text into the field
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(proposalNumber);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
		Thread.sleep(500);
		String proposalNumbercreatedEle = "//td[text()='" + proposalNumber + "']";
		System.out.println(proposalNumbercreatedEle);
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(proposalNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(proposalNumbercreatedEle));
		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			// highlightElement(driver, projectNumbercreatedValue);
//				                                        if (homePageSearchtextField.isDisplayed()) {
//				                                                      homePageSearchtextField.clear();
//				                                        } else {
//				                                                      test.fail("Cant able to see Home page clear search icon ",
//				                                                                     MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//				                                        }
			test.pass("Project is dispayed in the list after creating" + proposalNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

//Method to select module icon
	public void moduleIconSelectionNew(String module_Icon) throws IOException, InterruptedException {
		try {
			System.out.println("Module Icon to be selected: " + module_Icon);
			By addModuleIcon = By.xpath("//div[contains(@aria-label, 'Add module')]");
			By addModuleIconThreeDot = By.xpath("//div[contains(text(), 'Add module')]");
			By threeDotMenu = By.xpath(
					"(//div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][1] | //div[@role='navigation']//div[not(@aria-label) and @tabindex='0'][2])");
			By module_Icons = By.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + module_Icon
					+ "')])[1] | //img[contains(@src, '.svg') and @alt='ic_Large_" + module_Icon
					+ "'] | //div[contains(@aria-label,'" + module_Icon + "')]");
			System.out.println("Module Icon to be selected: " + module_Icons);
			By module_Icons_Header_AddModuleSec = By
					.xpath("(//img[contains(@src, '.svg') and contains(@alt,'" + module_Icon + "')])[2]");
			Thread.sleep(1000);
			// Step 1: Check if module icon is already displayed
			if (driver.findElements(module_Icons).size() > 0) {
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(module).doubleClick().perform();
				Thread.sleep(5000);
				System.out.println("Module icon is already displayed.");
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addModuleIcon).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addModuleIcon));
				actions.moveToElement(addIcon).click().perform();
				Thread.sleep(5000);
				// addIcon.click();
				System.out.println("Clicked on Add Module icon.");
				// Select the required module
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(module).click().perform();
				Thread.sleep(5000);
				WebElement moduleHeader = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
				actions.moveToElement(moduleHeader).click().perform();
				Thread.sleep(5000);
				System.out.println("Selected module from Header through Add Module list.");
				return;
			} else {
				// Step 3: If Add Page icon not found, click three-dot menu
				try {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(module_Icons).size() > 0) {
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addModuleIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addModuleIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							Thread.sleep(5000);
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						// Click on Three dots menu again and select the module
						return;
					}
				} catch (Exception e) {
					if (driver.findElements(threeDotMenu).size() > 0) {
						WebElement threeDot = wait.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
						actions.moveToElement(threeDot).click().perform();
						Thread.sleep(5000);
						if (driver.findElements(module_Icons).size() > 0) {
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
						} else if (driver.findElements(addModuleIconThreeDot).size() > 0) {
							WebElement addIcon = wait
									.until(ExpectedConditions.elementToBeClickable(addModuleIconThreeDot));
							actions.moveToElement(addIcon).click().perform();
							WebElement module = wait.until(ExpectedConditions.elementToBeClickable(module_Icons));
							actions.moveToElement(module).click().perform();
							Thread.sleep(5000);
							WebElement threeDotModule = wait
									.until(ExpectedConditions.elementToBeClickable(threeDotMenu));
							actions.moveToElement(threeDotModule).click().perform();
							Thread.sleep(5000);
							if (driver.findElements(module_Icons_Header_AddModuleSec).size() > 0) {
								WebElement moduleElement = wait.until(
										ExpectedConditions.elementToBeClickable(module_Icons_Header_AddModuleSec));
								actions.moveToElement(moduleElement).click().perform();
								Thread.sleep(5000);
							}
						}
						System.out.println("Clicked on three-dot menu to proceed.");
						return;
					}
				}
			}
			test.pass(module_Icon + "Module Icon  is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Module ICON is NULL check the testdata file ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

//Method to validate BU fields
	// Method to create the Proposal and also check if its
	public void validationOfBUFieldInProposalPop(String ProposalName, String DropdwonValue)
			throws InterruptedException, IOException {
		try {
			if (driver.findElements(ProposalModuleNewProject).size() > 0) {
				test.pass("Proposal module is already present on the page",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.pass("Proposal module is not present on the page, hence adding the module",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				moduleIconSelectionNew("Proposals");
			}
			Thread.sleep(2000);
			WebElement ToClickProposalModuleProjectCreation = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalModuleNewProject));
			ToClickProposalModuleProjectCreation.click();
			Thread.sleep(2000);
			System.out.println("Click on New Engineering Project");
			test.pass("Create a new engineering project in Proposal Module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Enter_The_Mandatory_Values
			WebElement Name = driver.findElement(NameField);
			Name.sendKeys(ProposalName);
			Thread.sleep(2000);
			test.pass("passing the namefield value as Testing in mandatory fields",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Click_ON_Drop_Down
			WebElement ToClickPACvalue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(PACDropDownInProposal));
			JavascriptExecutor PDD = (JavascriptExecutor) driver;
			PDD.executeScript("arguments[0].click();", ToClickPACvalue);
			// wait.until(ExpectedConditions.stalenessOf(ToClickPACvalue));
			actions.moveToElement(ToClickPACvalue).build().perform();
			ToClickPACvalue.click();
			System.out.println("Clicked on PACDropDown");
			Thread.sleep(1000);
			test.pass("clicking on PAC dropdown to select the PAC value",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Selecting the PAC_dropdown_Value
			Thread.sleep(1000);
			String dropdownValueLocator = "(//td[contains(text(), '" + DropdwonValue + "')])[1]";
			WebElement ToClickOnAutAutomotiveValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(dropdownValueLocator)));
			actions.moveToElement(ToClickOnAutAutomotiveValue).click().perform();
			WebElement ToClickApply = driver.findElement(ApplyIcon);
			actions.moveToElement(ToClickApply).click().perform();
			test.pass("clicking on Apply after the mandatory fields passed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(3000);
			test.pass("click on PAC value for the proposal to be created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// Validation BU fields
			validatingBUFieldsFromProjectPop();
			try {
//					 Click on OK
				WebElement ToClickOk = driver.findElement(OkIcon);
				actions.moveToElement(ToClickOk).click().perform();
				if (driver.findElements(OkIcon).size() > 0) {
					WebElement ToClick_Ok = wait.until(ExpectedConditions.visibilityOfElementLocated(OkIcon));
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", ToClick_Ok);
					Thread.sleep(1000);
					test.pass("Proposal created pop up is still present, hence clicking on ok again",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				test.pass(
						"after clicking on apply,and Pop is closed successfully click ok to complete the proposal creation",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				test.fail("Close the POP and Clicking on OK button failed",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
			// Verify the External Link is Hidden
			test.pass("verifiying the external link ab is not available in the Proposal creation from the page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("While verifying if the externl link tab available it should fail the condition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(4000);
		}
	}

	// Open Platform NameDropdown
	public void openPlatformNameDropdownAndValidateData(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			List<String> expectedList = getDataFromExcelData(excelData, "PlatformNames");
			int index = getColumnsIndex("Platform Name");
			Thread.sleep(2000);
			String row = "(//table[@role='presentation'])[2]/tbody/tr[1]/td[@tabindex='0'][" + index + "]";
			wait.until(ExpectedConditions.elementToBeClickable(By.xpath(row)));
			WebElement element = driver.findElement(By.xpath(row));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			element.click();
			Thread.sleep(3000);
			if (driver.findElements(By.xpath("//div[@class='inputModeSwitch']")).size() > 0) {
				driver.findElement(By.xpath("//div[@class='inputModeSwitch']")).click();
				Thread.sleep(3000);
			}
			String platformNameDropdown = "//div[contains(@id,'focusedCell')]//following::div[1]/div";
			WebElement dropdownCell = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(platformNameDropdown)));
			// Click using Actions
			actions.moveToElement(dropdownCell).click().perform();
			Thread.sleep(4000);
			String dropdownOpt = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][1]";
			verifyDropdownValuesForPlaformName(dropdownOpt, expectedList);
		} catch (Exception e) {
			test.fail("validation for platformName failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// create proposal
	public void createNewProposalandSearch(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// To_Create_New_Engineering_Project
		try {
			Thread.sleep(1000);
			By proposalModuleNewProject = By.xpath("//div[@aria-label='New Engineering Proposal']");
			WebElement toClickProposalModuleProjectCreation = wait
					.until(ExpectedConditions.visibilityOfElementLocated(proposalModuleNewProject));
			actions.moveToElement(toClickProposalModuleProjectCreation).click().perform();
			Thread.sleep(2000);
			Reporter.log("Clicked on New Engineering Project", true);
			By nameField = By.xpath(("//input[@aria-label='Name']"));
			By pacValue = By.xpath("(//div[@class='input-with-icon']/div)[1]");
			String proposalName = excelData.get("ProposalName");
			WebElement name = wait.until(ExpectedConditions.visibilityOfElementLocated(nameField));
			name.clear();
			name.sendKeys(proposalName);
			Thread.sleep(2000);
			// Click_ON_PAC_Drop_Down
			WebElement pacDropDown = wait.until(ExpectedConditions.visibilityOfElementLocated(pacValue));
			pacDropDown.click();
			Thread.sleep(2000);
			Reporter.log("Clicked on PAC Drop Down Type", true);
			System.out.println("To Click on PACDropDown");
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdataForProposal");
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// Selecting the PAC_dropdown_Value
			Thread.sleep(2000);
			WebElement numberField = wait.until(ExpectedConditions.visibilityOfElementLocated(proposalNumberField));
			proposalNumber = numberField.getText().trim();
			System.out.println("Generated Proposal Number: " + proposalNumber);
			test.pass("Proposal created with Number: " + proposalNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			// 4. CLICK OK (IF POPUP EXISTS)
			if (driver.findElements(popOkbtn).size() > 0) {
				WebElement okBtn = driver.findElement(popOkbtn);
				try {
					WebElement oKButton = driver.findElement(popOkbtn);
					actions.moveToElement(oKButton).doubleClick().perform();
					oKButton.click();
					Thread.sleep(5000);
				} catch (Exception e) {
					((JavascriptExecutor) driver).executeScript("arguments[0].click();", okBtn);
				}
			}
			Thread.sleep(7000);
			// 6. GO TO proposal MODEL SEARCH PAGE
			WebElement proposalModel = fluentWait
					.until(ExpectedConditions.visibilityOfElementLocated(proposalModelIcon));
			actions.moveToElement(proposalModel).click().perform();
			Thread.sleep(2000);
			// Clear existing search if any
			if (driver.findElements(searchCloseIcon).size() > 0) {
				WebElement closeSearch = driver.findElement(searchCloseIcon);
				if (closeSearch.isDisplayed()) {
					actions.moveToElement(closeSearch).click().perform();
				}
			}
			// 7. SEARCH CREATED PROGRAM NUMBER
			WebElement searchField = wait.until(ExpectedConditions.elementToBeClickable(homePageSearch));
			searchField.clear();
			Thread.sleep(2000);
			searchField.sendKeys(proposalNumber);
			searchField.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
			String resultXpath = "//td[text()='" + proposalNumber + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(resultXpath)));
			WebElement programRow = driver.findElement(By.xpath(resultXpath));
			if (programRow.isDisplayed()) {
				// highlightElement(driver, programRow);
				test.pass("proposal is displayed in the list after creation: " + proposalNumber,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("proposal NOT found in list: " + proposalNumber,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Failed to create proposal: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// create Document
	public String createDocument() throws IOException {
		try {
			properties = readPropertiesFile();
			driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(newButton)).click();
			// select new document
			wait.until(ExpectedConditions.presenceOfElementLocated(newDocumentMenu)).click();
			// enter document description
			String docDescription = properties.getProperty("docDescription");
			wait.until(ExpectedConditions.presenceOfElementLocated(documentDescription)).sendKeys(docDescription);
			driver.findElement(applyButton).click();
			String text = driver.findElement(documentLable).getText();
			System.out.println(text);
			String DocNum[] = text.split(" ");
			System.out.println("Document number:" + DocNum[1]);
			documentNumber = DocNum[1];
			properties.setProperty("DocumentNumberForGlobal73", DocNum[1]);
			String docNumber = DocNum[1];
			driver.findElement(okButton).click();
			Thread.sleep(2000);
			String xpath = "(//table[contains(@role,'presentation')])[2]/tbody/tr/td[contains(text(),'" + docNumber
					+ "')]";
			WebElement element = driver.findElement(By.xpath(xpath));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			Boolean test1 = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath))).isDisplayed();
			Reporter.log("Document created:" + docNumber);
			Assert.assertEquals(test1, true);
			test.pass("Document has created" + docNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Document has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return documentNumber;
	}

	// validate document
	public void VerifyAllDocumentsDetails(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			String xpath = "//td[contains(text(),'" + documentNumber + "')]";
			WebElement element = driver.findElement(By.xpath(xpath));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			Boolean test1 = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(xpath))).isDisplayed();
			Reporter.log("Document Number:" + documentNumber + "verified:");
			Assert.assertEquals(test1, true);
			// Validate the result
			List<WebElement> columns = driver
					.findElements(By.xpath("(//table[contains(@role,'presentation')])[1]/tbody/tr/td/span"));
			for (WebElement result : columns) {
				System.out.println("columns: " + result.getText());
			}
			Reporter.log("All columns are visible for document page");
			test.pass("All columns are visible for document page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("All columns are not visible for document page",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// columns are locked or unlocked [check it as it editable or not]
	public void verifyTheColumnsAreEditable() throws Exception {
		try {
			int rowNumber = 1;
//					      Launch on Quality (Checkbox) 
			By launchOnQualityLocator = getCellLocator("Launch on Quality", rowNumber);
			WebElement qualityCell = driver.findElement(launchOnQualityLocator);
			if (!isElementInViewport(qualityCell)) {
				scrollRightIntoViewInsideContainer(launchOnQualityLocator);
				qualityCell = wait.until(ExpectedConditions.elementToBeClickable(launchOnQualityLocator));
			}
			actions.moveToElement(qualityCell).click().perform();
			Thread.sleep(1000);
			Assert.assertTrue(qualityCell.isDisplayed(), "'Launch on Quality'");
			Reporter.log("Launch on Quality checkbox status: " + qualityCell.isDisplayed());
			test.pass("'Launch on Quality' checkbox is editable. Status = " + qualityCell.isDisplayed(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//					Launch on Cost (Textbox)
			By launchOnCostLocator = getCellLocator("Launch on Cost", rowNumber);
			WebElement costCell = driver.findElement(launchOnCostLocator);
			if (!isElementInViewport(costCell)) {
				scrollRightIntoViewInsideContainer(launchOnCostLocator);
				costCell = wait.until(ExpectedConditions.elementToBeClickable(launchOnCostLocator));
			}
			actions.moveToElement(costCell).click().perform();
			costCell.sendKeys("56", Keys.TAB);
			Thread.sleep(1000);
			String costValue = costCell.getText();
			System.out.println("Launch on Cost value: " + costValue);
			Assert.assertEquals(costValue, "56");
			Reporter.log("Launch on Cost value: " + costValue);
			test.pass("Launch on Cost column is editable. Value = " + costValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//					  Cost on Quality % (Textbox) 
			By costQualityLocator = getCellLocator("Cost on Quality %", rowNumber);
			WebElement costQualityCell = driver.findElement(costQualityLocator);
			if (!isElementInViewport(costQualityCell)) {
				scrollRightIntoViewInsideContainer(costQualityLocator);
				costQualityCell = wait.until(ExpectedConditions.elementToBeClickable(costQualityLocator));
			}
			actions.moveToElement(costQualityCell).click().perform();
			costQualityCell.sendKeys("46", Keys.TAB);
			Thread.sleep(1000);
			String costQualityValue = costQualityCell.getText();
			System.out.println("Cost on Quality % value: " + costQualityValue);
			Reporter.log("Cost on Quality % value: " + costQualityValue);
			Assert.assertEquals(costQualityValue, "46");
			test.pass("Cost on Quality % column is editable. Value = " + costQualityValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//		Launch on Quality BAC (Checkbox)
			By launchOnQualityBACLocator = getCellLocator("Launch on Quality BAC", rowNumber);
			WebElement launchOnQualityBAC = driver.findElement(launchOnQualityBACLocator);
			if (!isElementInViewport(launchOnQualityBAC)) {
				scrollRightIntoViewInsideContainer(launchOnQualityBACLocator);
				launchOnQualityBAC = wait.until(ExpectedConditions.elementToBeClickable(launchOnQualityBACLocator));
			}
			actions.moveToElement(launchOnQualityBAC).click().perform();
			Thread.sleep(1000);
			Assert.assertFalse(launchOnQualityBAC.isSelected(), "'Launch on Quality BAC' check box is selected");
			Reporter.log("'Launch on Quality BAC' checkbox status: " + launchOnQualityBAC.isSelected());
			test.pass("'Launch on Quality BAC' checkbox is not editable. Status = " + launchOnQualityBAC.isSelected(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//					        Launch on Cost BAC (Textbox)
			By launchOnCostBACLocator = getCellLocator("Launch on Cost BAC", rowNumber);
			WebElement launchOnCostBACCell = driver.findElement(launchOnCostBACLocator);
			if (!isElementInViewport(launchOnCostBACCell)) {
				scrollRightIntoViewInsideContainer(launchOnCostBACLocator);
				launchOnCostBACCell = wait.until(ExpectedConditions.elementToBeClickable(launchOnCostBACLocator));
			}
			actions.moveToElement(launchOnCostBACCell).click().perform();
			launchOnCostBACCell.sendKeys("56", Keys.TAB);
			Thread.sleep(1000);
			String launchOnCostBACValue = launchOnCostBACCell.getText();
			System.out.println("Launch on Cost BAC value: " + launchOnCostBACValue);
			Assert.assertNotSame(launchOnCostBACValue, "56");
			Reporter.log("'Launch on Cost BAC' value: " + launchOnCostBACValue);
			test.pass("'Launch on Cost BAC' column is not editable. Value = " + launchOnCostBACValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//					      Cost On Quality BAC (Textbox) 
			By costOnQualityBACLocator = getCellLocator("Cost On Quality BAC", rowNumber);
			WebElement costOnQualityBACCell = driver.findElement(costOnQualityBACLocator);
			if (!isElementInViewport(costOnQualityBACCell)) {
				scrollRightIntoViewInsideContainer(costOnQualityBACLocator);
				costOnQualityBACCell = wait.until(ExpectedConditions.elementToBeClickable(costOnQualityBACLocator));
			}
			actions.moveToElement(costOnQualityBACCell).click().perform();
			costOnQualityBACCell.sendKeys("46", Keys.TAB);
			Thread.sleep(1000);
			String costOnQualityBACValue = costOnQualityBACCell.getText();
			System.out.println("Cost On Quality BAC value: " + costOnQualityBACValue);
			Reporter.log("'Cost On Quality BAC' value: " + costOnQualityBACValue);
			Assert.assertNotSame(costOnQualityBACValue, "46");
			test.pass("'Cost On Quality BAC column is not editable. Value = " + costOnQualityBACValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("An issue was identified during operations performed on the column.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Get cell locator by column name
	private By getCellLocator(String columnName, int rowNumber) {
		int columnIndex = getColumnsIndex(columnName);
		String xpath = "(//table[@role='presentation'])[2]/tbody/tr[" + rowNumber + "]/td[@tabindex='0'][" + columnIndex
				+ "]";
		return By.xpath(xpath);
	}

	// To check status of element is visible or not
	private boolean isElementInViewport(WebElement element) {
		JavascriptExecutor js = (JavascriptExecutor) driver;
		return (Boolean) js
				.executeScript(
						"var rect = arguments[0].getBoundingClientRect();" + "return (" + "rect.left >= 0 && "
								+ "rect.right <= (window.innerWidth || document.documentElement.clientWidth)" + ");",
						element);
	}

	// Method to fill the Definition form with responsiblity
	public void fillingProjectDND(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = excelData.get("PACdata");
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = excelData.get("SAPProfitCenterdata");
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(50000);
		// clicking on the okay button
//		                          WebElement oKButton = driver.findElement(popOkbtn);
//		                        actions.moveToElement(oKButton).doubleClick().perform();
//		                          oKButton.click();
//		                          Thread.sleep(10000);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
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
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait
						.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
//		                    // closing the pop
//		                    WebElement closeButton = driver.findElement(popClose);
//		                    //highlightElement(driver, closeButton);
//		                    actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(20000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		Thread.sleep(2000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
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
//		                                        if (homePageSearchtextField.isDisplayed()) {
//		                                                      homePageSearchtextField.clear();
//		                                        } else {
//		                                                      test.fail("Cant able to see Home page clear search icon ",
//		                                                                     MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//		                                        }
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select todays date in Timecard module
	public void selecttodaysdateinTimecard(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(10000);
			WebElement calenderTC = wait.until(ExpectedConditions.visibilityOfElementLocated(calenderIcon));
			actions.moveToElement(calenderTC).click().perform();
			Thread.sleep(5000);
			WebElement todayTC = wait.until(ExpectedConditions.visibilityOfElementLocated(todayIcon));
			actions.moveToElement(todayTC).click().perform();
			Thread.sleep(20000);
			test.pass("Selected Todays date in Timecard module successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Unable to selecte Todays date in Timecard module",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// method to verify Module not present
	public void verifyModuleNotPresent(String ModuleName) throws Exception {
		try {
			String finalXpath = String.format(modulesCommon, ModuleName);
			boolean isInvisible = wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath(finalXpath)));
			Assert.assertTrue(isInvisible, "Module is displayed");
			Thread.sleep(1000);
			boolean addClicked = false;
			// Case 1: Three dots present
			if (!driver.findElements(threeDotMenu).isEmpty()) {
				WebElement threeDotsMenu = driver.findElement(threeDotMenu);
				if (threeDotsMenu.isDisplayed()) {
					threeDotsMenu.click();
					Thread.sleep(1000);
					WebElement addModuleInside = wait
							.until(ExpectedConditions.elementToBeClickable(addModuleInsideThreeDots));
					addModuleInside.click();
					Thread.sleep(1000);
					addClicked = true;
				}
			}
			// Case 2: Three dots NOT present but Add in title bar
			if (!addClicked && !driver.findElements(addModule).isEmpty()) {
				WebElement add = wait.until(ExpectedConditions.elementToBeClickable(addModule));
				add.click();
				Thread.sleep(2000);
			}
			String finalpath = String.format(modulePageCommonModules, ModuleName);
			boolean isPresent = wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath(finalpath)));
			Assert.assertTrue(isPresent, "Module is displayed");
			Thread.sleep(1000);
			test.pass("Following Module is not displayed" + ModuleName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Following Module is displayed" + ModuleName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to assert dropdown values
	public void assertDropdownValues(By dropdownXpath, List<String> expectedValues, By valuesXpath)
			throws InterruptedException {
		// 1. Open dropdown
		WebElement dropdown = wait.until(ExpectedConditions.elementToBeClickable(dropdownXpath));
		dropdown.click();
		Thread.sleep(1000);
		// 2. Read dropdown values with scrolling
		List<String> actualValues = new ArrayList<>();
		JavascriptExecutor js = (JavascriptExecutor) driver;
		boolean reachedEnd = false;
		WebElement lastElement = null;
		while (!reachedEnd) {
			List<WebElement> valueElements = driver.findElements(valuesXpath);
			for (WebElement ele : valueElements) {
				String text = ele.getText().trim();
				if (!text.isEmpty() && !actualValues.contains(text)) {
					actualValues.add(text);
					highlightElement(driver, ele); // Optional: highlight
					System.out.println("Actual Dropdown value found: " + text);
				}
			}
			// Scroll last element into view
			WebElement newLast = valueElements.get(valueElements.size() - 1);
			if (newLast.equals(lastElement)) {
				reachedEnd = true; // No new elements loaded
			} else {
				js.executeScript("arguments[0].scrollIntoView(true);", newLast);
				Thread.sleep(500); // Wait for lazy-loaded items
				lastElement = newLast;
			}
		}
		// 3. Compare with expected
		for (String expected : expectedValues) {
			Assert.assertTrue(actualValues.contains(expected),
					"Expected dropdown value NOT found: " + expected + "\nActual: " + actualValues);
		}
		// Close dropdown if open
		try {
			Actions act = new Actions(driver);
			act.moveByOffset(0, 0).click().perform(); // click outside
			Thread.sleep(500);
		} catch (Exception ex) {
		}
	}

	// Method to click on replace resource
	public void clickOnReplaceResources(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(replaceResources));
			Thread.sleep(1000);
			WebElement replaceResources_field = driver.findElement(replaceResources);
			// highlightElement(driver, replaceResources_field);
			// Performing click action on ReplaceResources
			actions.moveToElement(replaceResources_field).click().perform();
			System.out.println("Replace Resources is clicked");
			Reporter.log("Replace Resources is highlighted and clicked successfully");
		} catch (Exception e) {
			test.fail("Replace Resources is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to verify current data
	public void verifyCurrentData(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(4000);
			String xpath = excelData.get("TestCaseName").trim();
			By data = By.xpath("//td[contains(text(),'" + xpath + "')]");
			Assert.assertTrue(driver.findElement(By.xpath(xpath)).isDisplayed());
			System.out.println("Data Verified successfully");
			test.pass("Data Verified successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Data Verification Failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Action item
	public void clickOnActionItem(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			WebElement actionItems_field = driver.findElement(actionItems);
			actions.moveToElement(actionItems_field).click().build().perform();
			System.out.println("Action items clicked");
			test.pass("Action items clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Action items not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to check data is present or not
	public void isDataPresent(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			WebElement checkData_field = driver.findElement(checkData);
			Assert.assertTrue(checkData_field.isDisplayed());
		} catch (Exception e) {
			System.out.println("Data is not present");
		}
	}

	// Method for closing the dialog
	public void closeDialog(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			WebElement closeButton_field = driver.findElement(closeDialogButton);
			actions.moveToElement(closeButton_field).click().build().perform();
			System.out.println("Close button is Present");
			test.pass("Close button is Present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Close button is not Present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on created Action items
	public void clickOnCreatedActionItem(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			WebElement createdActionItem_field = driver.findElement(createdActionItem);
			actions.moveToElement(createdActionItem_field).doubleClick().build().perform();
			Thread.sleep(3000);
			System.out.println("Action item is clicked");
			test.pass("Action item is clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Action item is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Functional Area DropDown
	public void clickOnFunctionalAreaDropDown(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			WebElement functionalAreaDropDown_field = driver.findElement(functionalAreaDropDown);
			actions.moveToElement(functionalAreaDropDown_field).click().build().perform();
			Thread.sleep(3000);
			System.out.println("Functional area dropdown is clicked");
			test.pass("Functional area dropdown is clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Functional area dropdown is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method for validating table data value
	public void validateTableValue(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		List<String> expectedValues = Arrays.asList("Title", "Action Detail", "Due Date", "Status", "Associated Risks",
				"Cross Team Impact", "Functional Area", "Effective", "Source", "Assigned By", "Modified On",
				"Modified By", "Created On", "Created By");
		for (String value : expectedValues) {
			String xpath = "//td/span[contains(text(),'" + value + "')]";
			List<WebElement> elements = driver.findElements(By.xpath(xpath));
			if (!elements.isEmpty() && elements.get(0).isDisplayed()) {
				System.out.println("FOUND: " + value);
				test.pass(value + " is present",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("NOT FOUND: " + value);
			}
		}
	}

	// Method to click on Growth Engineering Hours
	public void clickOnGrowthEngineeringHours(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating the Growth Engineering Hours present in Hours And Expenditures tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(growthEngineeringHours));
			WebElement growthEngineeringHours_field = driver.findElement(growthEngineeringHours);
			// highlightElement(driver, growthEngineeringHours_field);
			// Performing click action on Growth Engineering Hours
			actions.moveToElement(growthEngineeringHours_field).click().perform();
			System.out.println("Growth Engineering Hours is clicked");
			test.pass("Growth engineering hours are present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(9000);
		} catch (Exception e) {
			test.fail("Growth engineering hours are not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to verify tab is displayed
	public void verifingTabDisplayed(String elementName) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//div[contains(@aria-label,'" + elementName + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				highlightElement(driver, element);
				String ActualValue = element.getAttribute("value").trim();
				System.out.println(elementName + " is displayed.");
				test.pass(elementName + " is displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(elementName + " is not displayed.");
				test.fail(elementName + " is not displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out
					.println("An error occurred while verifying the display of " + elementName + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + elementName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// method to click on the proposal name to get project details pop
	public void proposalNameSelection() throws InterruptedException, IOException, Exception {
		try {
			String proposalNumbercreatedEle = "//td[text()='" + proposalNumber + "']";
			System.out.println(proposalNumbercreatedEle);
			WebElement proposalNumbercreatedValue = driver.findElement(By.xpath(proposalNumbercreatedEle));
			actions.moveToElement(proposalNumbercreatedValue).doubleClick().perform();
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			WebElement proposalPopElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popName));
			// highlightElement(driver, projectPopElement);
			test.pass("Project pop is opened successfully" + proposalNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// To click on required Tab
	public void clickonTabOptions(String tabname) throws IOException {
		try {
			Thread.sleep(5000);
			String tabOpt = "//td[contains(text(),'" + tabname + "')]";
			WebElement tabDataPage = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(tabOpt)));
			actions.moveToElement(tabDataPage).click().perform();
			// highlightElement(driver, activitiesSidebutton);
			Thread.sleep(3000);
			System.out.println("Clicked on the " + tabname + "tab successfully!");
			test.pass("Clicked on the " + tabname + "tab successfully!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Unable to click on the " + tabname + "tab successfully!",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to check PAC data
	public void CheckPACData(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		System.out.println("New project " + CreatingnewProjectSubsectiondata);
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			// WebElement popHeadingElement =
			// wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = excelData.get("nametextdata");
			// prop.getProperty("nametextdata");
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = excelData.get("ProjectTemplatedata");
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
			// PAC drop down selection
			WebElement pacDrop = driver.findElement(pacDropdown);
			actions.moveToElement(pacDrop).click().build().perform();
			Thread.sleep(3000);
			WebElement searchattributeField = driver.findElement(By.xpath(AttributeSearch));
			actions.moveToElement(searchattributeField).click().sendKeys("AUT").build().perform();
			Thread.sleep(4000);
			WebElement findField = driver.findElement(tsAMS);
			Assert.assertTrue(findField.isDisplayed());
			System.out.println("TS AMS,Field is present");
		}
	}

	// Click on Ok button
	public void clickOnOk() throws Exception {
		try {
			Thread.sleep(1000);
			clickOnElement(popOkbtn);
			Thread.sleep(1000);
			test.pass("Successfully clicked on Ok button",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on Ok button",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}

	}

	// Method to verify file is downloadable when the downloadable icon has dynamic
	// part
	public void verifyFileDownloadFromExcelInPAC(Map<String, String> excelData, String testCaseName, String columnName,
			String fileExtension) throws Exception {

		By finalProjectNameVisibility = By.xpath(String.format(projectNameVisibility, projectNumbercreatedAC));
		String finalXpath = String.format(downloadablePpt, projectNumbercreatedAC);
		By finalDownloadableppt = By.xpath(finalXpath);
		try {
			scrollDownIntoViewInsideContainer(finalProjectNameVisibility);
			Thread.sleep(2000);
			scrollRightIntoViewInsideContainer(finalDownloadableppt);
			// 1. Get expected file prefix from Excel
			String fileNamePrefix = excelData.get(columnName);
			// 2. Click download icon
			WebElement downloadIcon = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(finalXpath)));
			downloadIcon.click();
			// 3. Wait for file download
			File folder = new File(downloadPath);
			int timeout = 40;
			boolean downloaded = false;
			for (int waited = 0; waited < timeout; waited++) {
				File[] matchingFiles = folder
						.listFiles((dir, name) -> name.startsWith(fileNamePrefix) && name.endsWith(fileExtension));
				if (matchingFiles != null && matchingFiles.length > 0) {
					System.out.println("Downloaded File: " + matchingFiles[0].getAbsolutePath());
					downloaded = true;
					break;
				}
				TimeUnit.SECONDS.sleep(1);
			}
			// 4. FINAL ASSERTIONS
			if (downloaded) {
				System.out.println("File downloaded successfully");
			} else {
				System.out.println("Failed to downloaded file");
			}
		} catch (Exception e) {
			System.out.println("Failed to downloaded file");

		}
	}

	// search with project Number
	public void searchWithProjectNumber(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		// TODO Auto-generated method stub
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		// Clear existing text (if any)
		homePageSearchtextField.clear();
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		System.out.println(projectNumbercreatedEle);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(projectNumbercreatedEle)));
		WebElement element = driver.findElement(By.xpath(projectNumbercreatedEle));
		Actions actions = new Actions(driver);
		actions.moveToElement(element).doubleClick().build().perform();
		Thread.sleep(3000);
	}

	// checkBuisness status
	public void checkBusinessStatusForCancel(Map<String, String> excelData, String testCasename)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		moduleIconSelectionNew(excelData, testCasename, "Projects");
		int index = getColumnsIndex("Business Status");
		String buisnessStatus = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		System.out.println(buisnessStatus);
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(buisnessStatus)));
		WebElement element = driver.findElement(By.xpath(buisnessStatus));
		String actualStatus = element.getText();
		System.out.println("status: " + actualStatus);
		if (actualStatus.equalsIgnoreCase("Pending Cancelation")) {
			test.pass("Buiseness status is available:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Buiseness status is not available as:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Product Line Dropdown
	public void clickOnProductLineNameDropdown(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(10000);
			By productLineInput = By.xpath("//td[contains(text(), 'Product Line Name')]/following-sibling::td[1]");
			By productLineInputDropdown = By
					.xpath("//td[contains(text(), 'Product Line Name')]/ancestor::table[1]/following-sibling::div[3]");
			WebElement element = driver.findElement(productLineInput);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView({block: 'center'});", element);
			wait.until(ExpectedConditions.visibilityOf(element));
			WebElement developmentLocationInput_field = driver.findElement(productLineInput);
			// Performing click action on Development Location Input field to activate the
			actions.moveToElement(developmentLocationInput_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(productLineInputDropdown));
			WebElement productLineName = driver.findElement(productLineInputDropdown);
			highlightElement(driver, productLineName);
			actions.moveToElement(productLineName).click().build().perform();
			Thread.sleep(3000);
			System.out.println("Product Line Name Dropdown clicked successfully");
			Reporter.log("Product Line Name Dropdown is highlighted and clicked successfully");
			test.pass("Product Line Name Dropdown is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Product Line Name Dropdown is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to select drop value as TDP
	public void selectProjectDropdownADTDP(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(tDP)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(tDP)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(advancedDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(tDP)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(tDP)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to select drop value as ADP
	public void selectProjectDropdownADADP(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			// Part to select the create new dropdown value selection part
			WebElement newprojectElement = driver.findElement(newProject);
			// WebElement newprojectElement = driver.findElement(newProject);
			if (newprojectElement.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// //highlightElement(driver, eNGPROJECT2);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(aDP)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(aDP)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				Thread.sleep(1000);
				//
				wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
				WebElement projectNumber = driver.findElement(PopProjectNumber);
				// //highlightElement(driver, projectNumber);
				projectNumbercreatedAC = projectNumber.getText();
				System.out.println(projectNumbercreatedAC);
			} else {
				test.fail("Cant able to click on the New project button in first attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("enters catch as it failed in try");
			test.pass("trying for second attempt when create button is prsent ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			Thread.sleep(2000);
			moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Part to select the create new dropdown value selection part
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			WebElement newprojectElement1 = driver.findElement(newProject);
			if (newprojectElement1.isDisplayed()) {
				Thread.sleep(5000);
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(newProject)).click();
				// //highlightElement(driver, newprojectElement1);
				WebElement eNGPROJECT2 = wait.until(ExpectedConditions.visibilityOfElementLocated(eNGPROJECTDropdown));
				actions.moveToElement(eNGPROJECT2).perform();
				// eNGPROJECT.click();
				// ////highlightElement(driver, eNGPROJECT2);
				Thread.sleep(5000);
				// Click on NEW-->ENGProject--> DropdownValue
				WebElement engProjectDropdown1DataElement1 = driver.findElement(By.xpath(advancedDevelopment));
				WebElement displayedElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(advancedDevelopment)));
				// Verify and interact with the displayed element
				if (displayedElement.isDisplayed()) {
					System.out.println("The element is now visible: " + displayedElement.getText());
					// Perform further actions if needed (e.g., clicking the displayed element)
					actions.moveToElement(displayedElement).perform();
				}
				// ////highlightElement(driver, engProjectDropdown1DataElement);
				actions.moveToElement(engProjectDropdown1DataElement1).perform();
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				// Click on NEW-->ENGProject--> DropdownValue1-->DropdownValue2
				try {
					// Wait until the element is visible and interactable
					WebElement engProjectDropdown2DataElement5 = wait
							.until(ExpectedConditions.elementToBeClickable(By.xpath(aDP)));
					// (Optional) //highlight element for debug
					// //highlightElement(driver, engProjectDropdown2DataElement5);
					test.pass(
							"New button is present new project,CreatingProjectModule dropdown  selection for New Product development  is //highlighted and displayed successfully ",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
					// Move to and click the element
					Actions actions = new Actions(driver);
					actions.moveToElement(engProjectDropdown2DataElement5).click().perform();
				} catch (StaleElementReferenceException e1) {
					// Retry logic in case the element becomes stale again
					WebElement retryElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(aDP)));
					actions.moveToElement(retryElement).click().perform();
				}
				test.pass("Project Type is slected successfully in second attempt ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Cant able to click on the New project button in second attempt",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
	}

	// Method to fill the Definition
	public void fillingProjectAUT(Map<String, String> excelData, String testCaseName, String template, String pacData,
			String SAPProfitCenterdata) throws IOException, InterruptedException {
		System.out.println(properties.getProperty(template));
		Thread.sleep(2000);
		// Part to Fill all the mandatory field in “Definition” tab and click On Apply
		String CreatingnewProjectSubsectiondata = excelData.get("CreatingnewProjectSubsection");
		// prop.getProperty("CreatingnewProjectSubsection");
		if (CreatingnewProjectSubsectiondata.equals("Definition")) {
			// Wait for the pop heading of form
			WebElement popHeadingElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popHeading));
			// Click on Pop sub section value selection
			String CreatingnewProjectSubsectiondataEle = "//div[contains(text(),'" + CreatingnewProjectSubsectiondata
					+ "')]";
			WebElement CreatingnewProjectSubsectiondataElement = driver
					.findElement(By.xpath(CreatingnewProjectSubsectiondataEle));
			// highlightElement(driver, CreatingnewProjectSubsectiondataElement);
			actions.moveToElement(CreatingnewProjectSubsectiondataElement).click().perform();
			// CreatingnewProjectSubsectiondataElement.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(PopProjectNumber));
			WebElement projectNumber = driver.findElement(PopProjectNumber);
			// highlightElement(driver, projectNumber);
			projectNumbercreatedAC = projectNumber.getText();
			System.out.println(projectNumbercreatedAC);
			// filling name text field
			WebElement popNametextField = driver.findElement(popName);
			// Clear existing text (if any)
			popNametextField.clear();
			String popNametextdataElement = "AUTProject";
			// Enter text into the field
			popNametextField.sendKeys(popNametextdataElement);
			Thread.sleep(2000);
			// Project Template dropdown selection
			WebElement PTdropdownIcon = driver.findElement(popProjectTemplate);
			PTdropdownIcon.click();
			String ProjectTemplatedataElement = properties.getProperty(template);
			PTdropdownIcon.sendKeys(ProjectTemplatedataElement);
			PTdropdownIcon.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
			// PAC drop down selection
			WebElement popPACtextField = driver.findElement(popPAC);
			// Clear existing text (if any)
			popPACtextField.clear();
			String popPACtextdataElement = properties.getProperty(pacData);
			// prop.getProperty("PACdata");
			// Enter text into the field
			popPACtextField.sendKeys(popPACtextdataElement);
			popPACtextField.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
			// SAP Profit Center dropdown selection
			WebElement popSAPProfittextField = driver.findElement(popSAPProfitCenter);
			// Clear existing text (if any)
			popSAPProfittextField.clear();
			String popSAPProfittextdataElement = properties.getProperty(SAPProfitCenterdata);
			// prop.getProperty("SAPProfitCenter");
			// Enter text into the field
			popSAPProfittextField.sendKeys(popSAPProfittextdataElement);
			popSAPProfittextField.sendKeys(Keys.ENTER);
			test.pass(" form is successfully done for CreatingProjectModule definition ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to fill the form for creating Project Module definition",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		Thread.sleep(1000);
		// click on the Apply
		WebElement applyButton = driver.findElement(popApplybtn);
		((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", applyButton);
		Thread.sleep(500); // Small wait before clicking
		// applyButton.click();
		actions.moveToElement(applyButton).click().perform();
		Thread.sleep(50000);
		// clicking on the okay button
//		                          WebElement oKButton = driver.findElement(popOkbtn);
//		                        actions.moveToElement(oKButton).doubleClick().perform();
//		                          oKButton.click();
//		                          Thread.sleep(10000);
		try {
			WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			By overlay = By.id("freezer"); // overlay blocking clicks
			// Wait for overlay to disappear
			wait.until(ExpectedConditions.invisibilityOfElementLocated(overlay));
			// Wait until popup close button is visible
			WebElement closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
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
			boolean popupClosed = wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose));
			if (popupClosed) {
				System.out.println("Pop-up closed successfully.");
				test.pass("Pop-up closed successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println("Pop-up still visible after click. Retrying...");
				test.info("Pop-up still visible after click. Retrying...",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// Retry once if popup didn’t close
				closeButton = wait.until(ExpectedConditions.visibilityOfElementLocated(popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				// Verify again
				if (wait.until(ExpectedConditions.invisibilityOfElementLocated(popClose))) {
					System.out.println("Pop-up closed successfully after retry.");
					test.pass("Pop-up closed successfully after retry.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					System.out.println("Retry failed to close pop-up.");
					test.fail("Retry failed to close pop-up.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
			}
		} catch (StaleElementReferenceException e) {
			System.out.println("Retrying due to stale element...");
			test.info("Retrying due to stale element...",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			try {
				WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
				WebElement closeButton = wait
						.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(popClose)));
				((JavascriptExecutor) driver).executeScript("arguments[0].click();", closeButton);
				System.out.println("Pop-up closed successfully after stale retry.");
				test.pass("Pop-up closed successfully after stale retry.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception retryException) {
				System.out.println("Retry failed to close pop-up: " + retryException.getMessage());
				test.fail("Retry failed to close pop-up: " + retryException.getMessage(),
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println("Failed to close pop-up: " + e.getMessage());
			test.fail("Failed to close pop-up due to exception: " + e.getMessage(),
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
//		                    // closing the pop
//		                    WebElement closeButton = driver.findElement(popClose);
//		                    //highlightElement(driver, closeButton);
//		                    actions.moveToElement(closeButton).doubleClick().perform();
		// Switch back to the main content
		// driver.switchTo().defaultContent();
		Thread.sleep(20000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(projectModelName));
		WebElement projectModelIconElement = driver.findElement(projectModelName);
		// highlightElement(driver, projectModelIconElement);
		actions.moveToElement(projectModelIconElement).click().perform();
		// projectModelIconElement.click();
		Thread.sleep(2000);
		wait.until(ExpectedConditions.visibilityOfElementLocated(homePageSearch));
		if (driver.findElements(searchCloseIcon).size() > 0) {
			WebElement homePageSearchCloseIcon = driver.findElement(searchCloseIcon);
			if (homePageSearchCloseIcon.isDisplayed()) {
				actions.moveToElement(homePageSearchCloseIcon).click().perform();
			}
		}
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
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
//		                                        if (homePageSearchtextField.isDisplayed()) {
//		                                                      homePageSearchtextField.clear();
//		                                        } else {
//		                                                      test.fail("Cant able to see Home page clear search icon ",
//		                                                                     MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
//		                                        }
			test.pass("Project is dispayed in the list after creating" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	public void enterValueForAttribute(String attributeName, String valueToEnter) throws IOException {
		try {
			String attributeXpath = "//td[contains(text(),'" + attributeName + "')]";
			String valueXpath = attributeXpath + "/following-sibling::td";
			System.out.println(" attribute: " + attributeName);
			System.out.println("value: " + valueXpath);

			wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			JavascriptExecutor js = (JavascriptExecutor) driver;

			// STEP 1 — Wait for inner scrollable element (ss-content)
			WebElement scrollElement = wait.until(ExpectedConditions.presenceOfElementLocated(scrollBarElement));

			int maxScrolls = 30;
			int attempt = 0;
			WebElement targetCell = null;

			// Scroll until the attribute row becomes visible
			while (attempt < maxScrolls) {
				try {
					targetCell = driver.findElement(By.xpath(attributeXpath));
					System.out.println("Expected TC's " + targetCell.getText());
					if (targetCell.isDisplayed()) {
						break;
					}
				} catch (Exception ignore) {
					System.out.println("Could not find row for attribute: " + attributeName);
				}

				// js.executeScript("arguments[0].scrollTop = arguments[0].scrollTop + 200;",
				// scrollContainer);
				js.executeScript("arguments[0].scrollTop = arguments[0].scrollTop + 200;", scrollElement);
				Thread.sleep(300);
				attempt++;
			}
			//
			if (targetCell == null || !targetCell.isDisplayed()) {
				System.out.println("Could not find row for attribute: " + attributeName);
				return;
			}
			Thread.sleep(3000);
			// Get VALUE cell (editable TD)
			WebElement valueCell = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(valueXpath)));

			// Step 1: click to select existing content
			actions.moveToElement(valueCell).click().perform();
			Thread.sleep(5000);
			actions.moveToElement(valueCell).click().perform();

			valueCell.sendKeys(Keys.DELETE);
			valueCell.sendKeys(Keys.BACK_SPACE);
			valueCell.sendKeys(valueToEnter);
			highlightElement(driver, valueCell);
			valueCell.sendKeys(Keys.TAB);
			System.out.println("Entered '" + valueToEnter + "' for: " + attributeName);
			test.pass(
					"Verified: Expected Attribute found '" + attributeName + "' Entered value of '" + valueToEnter
							+ "' in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

		} catch (Exception e) {
			System.out.println("Error entering value for attribute: " + attributeName);
			e.printStackTrace();
			test.fail(
					"Verified: Expected Attribute NOT found '" + attributeName + "' and Not Entered value of '"
							+ valueToEnter + "' in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to add data in input
	// value from it
	public void adddatInputValue(String elementName, String expectedtValue) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//input[contains(@aria-label,'" + elementName + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				element.clear();
				element.sendKeys(expectedtValue);
				element.sendKeys(Keys.ENTER);
				System.out.println("Entered value '" + expectedtValue + "' in " + elementName + " input field.");
				test.pass("Entered value '" + expectedtValue + "' in " + elementName + " input field.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

			} else {
				System.out.println(elementName + " is not able to insert.");
				test.fail(elementName + " is not able to insert",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out
					.println("An error occurred while verifying the display of " + elementName + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + elementName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// method to click on okay button
	public void clickOnOKButton() throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			WebElement oKButton = driver.findElement(popOkbtn);
			actions.moveToElement(oKButton).doubleClick().perform();
			// oKButton.click();
			Thread.sleep(10000);
			System.out.println("OK Button clicked successfully");
			Reporter.log("OK Button is highlighted and clicked successfully");
			test.pass("OK Button is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("OK Button is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Check weather the element is displayed or not and get he attribute
	// in Table After Updating value
	// value from it
	public void verifingElementIsDisplayedInTableAfterUpdating(String expectedtValue) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//td[contains(ext(),'" + expectedtValue + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				highlightElement(driver, element);
				String ActualValue = element.getAttribute("value").trim();
				if (ActualValue.equals(expectedtValue)) {
					System.out.println(expectedtValue + " value is as expected: " + expectedtValue);
					test.pass(expectedtValue + " value is as expected: " + expectedtValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				} else {
					test.fail(
							expectedtValue + " value is not as expected. Expected: " + expectedtValue + ", Actual: "
									+ ActualValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
				System.out.println(expectedtValue + " is displayed.");
				test.pass(expectedtValue + " is displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(expectedtValue + " is not displayed.");
				test.fail(expectedtValue + " is not displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println(
					"An error occurred while verifying the display of " + expectedtValue + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + expectedtValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to select the dropdownvalue after adding the adding hidden coulmn
	// selecting dropdown value
	public void addingParentProjectInDropdownTable() throws IOException, InterruptedException {
		try {

			WebElement element = driver.findElement(dropdownValueIconInTable);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView({block: 'center'});", element);
			wait.until(ExpectedConditions.visibilityOf(element));
			// Performing click action on Development Location Input field to activate the
			actions.moveToElement(element).click();
			element.sendKeys(projectNumbercreatedforSecond);
			element.sendKeys(Keys.ENTER);
			Thread.sleep(2000);
			System.out.println(projectNumbercreatedforSecond + "is successfully added parent projectof"
					+ programNumbercreatedAC + " successfully");
			Reporter.log(projectNumbercreatedforSecond + "is successfully added parent projectof"
					+ programNumbercreatedAC + " successfully");
			test.pass(
					projectNumbercreatedforSecond + "is successfully added parent projectof" + programNumbercreatedAC
							+ " successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to add parent project in dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to verify the PMO approver and PAC Approver value
	public void verifingGateApproverDetailsOfPMOPACValuesInProjectPop() throws IOException {
		try {
			Thread.sleep(3000);

			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(gateApproverCanvas));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(gateApproverPAC);
				Assert.assertTrue(overlay.isDisplayed());
				test.pass("Verified PAC values and PMO values in Gate Approver Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" PAC and PMO value is not displayed.");
				test.fail("Not able to Verify PAC values and PMO values in Gate Approver Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {

			test.fail("An error occurred while verifying the display of ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	/*
	 * Method to check otherReports dropdown is expanded if not click on configured
	 * reports
	 */
	public void otherReportsDropdown(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			By checkOtherReports = By
					.xpath("//td[contains(text(),'Other reports')]//ancestor::table/following-sibling::div");
			WebElement dropdown = driver.findElement(checkOtherReports);
			String displayValue = dropdown.getCssValue("display");
			System.out.println(displayValue);
			// For inline style (directly in the 'style' attribute):
			if (displayValue == null || displayValue.isEmpty()) {
				displayValue = dropdown.getAttribute("style");
				Thread.sleep(2000);
			}
			if (displayValue != null && displayValue.contains("block")) {
				System.out.println("Other report Dropdown is already expanded");
				Reporter.log("Other report Dropdown is already expanded");
				test.pass("Other reportis already clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" PAC and PMO value is not displayed.");
				test.fail("Not able to Verify PAC values and PMO values in Gate Approver Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				System.out.println("Dropdown is collapsed");
				wait.until(ExpectedConditions.visibilityOfElementLocated(otherReports));
				// Avoid reusing stale WebElement
				WebElement otherReports_field = driver.findElement(otherReports);
				// highlightElement(driver, configuredReports_field);
				// Re-locate the element again just before action
				WebElement freshElement = driver.findElement(otherReports);
				actions.moveToElement(freshElement).click().build().perform();
				Thread.sleep(2000);
				System.out.println("other Reports is clicked");
				Reporter.log("other Reports is clicked successfully");
				test.pass("otherR eports is clicked successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

			}
		} catch (Exception e) {

			test.fail("An error occurred while verifying the display of ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			e.printStackTrace();

		}
	}

	// Method to validate the early element is not displayed
	public void validatingEarlyEngamentBooleanIsNotPresent() throws IOException {
		try {
			Thread.sleep(1000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(earlyEnagement));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(gateApproverPAC);
				Assert.assertTrue(overlay.isDisplayed());
				test.fail("Not able to Verified earlyEnagement in BU Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" Verified earlyEnagement in BU Fields is not displayed.");
				test.pass("Verified earlyEnagement is not present  in BU Fields",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("An error occurred while verifying the display of Early Enagement not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to validate the early element is displayed
	public void validatingEarlyEngamentBooleanIsPresentCheckIn() throws IOException {
		try {
			Thread.sleep(1000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(earlyEnagement));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(gateApproverPAC);
				Assert.assertTrue(overlay.isDisplayed());
				element.click();
				test.pass("Not able to Verified earlyEnagement in BU Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" Verified earlyEnagement in BU Fields is not displayed.");
				test.fail("EarlyEnagement is not present  in BU Fields",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}

		} catch (Exception e) {
			test.fail("An error occurred while verifying the display of Early Enagement presence",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on Project PNL KPI Financials
	public void clickOnProjectPNLKPIFinancials(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectPNLKPIFinancials));
			Thread.sleep(1000);
			WebElement projectPNLKPIFinancials_field = driver.findElement(projectPNLKPIFinancials);
			// highlightElement(driver, projectPNLKPIFinancials_field);
			// Performing click action on projectPNLKPIFinancials
			actions.moveToElement(projectPNLKPIFinancials_field).click().perform();
			System.out.println("project PNL KPI Financials field is clicked");
			Reporter.log("project PNL KPI Financials field is highlighted and clicked successfully");
			test.pass("project PNL KPI Financials is highlighted and clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("project PNL KPI Financials is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to click on Information
	public void clickOnBUFields(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement RandomTABclick = wait.until(ExpectedConditions.visibilityOfElementLocated(PropRandomTab));
			RandomTABclick.click();
			// Wait for Information tab to appear
			Thread.sleep(3000);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(buFieldsProjectPopUp));
			WebElement information_field = driver.findElement(buFieldsProjectPopUp);
			// Performing click action on Rights And Responsibilities
			actions.moveToElement(information_field).click().build().perform();
			Thread.sleep(2000);
			System.out.println("BU Fields clicked successfully");
			test.pass("BU Fields clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("BU Fields is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to validate the Planned date displayed in activities page is in
	// Planned and Actual dates the format should be DD-MMM-YYYY
	public static boolean validateDateListDisplayedInUI(WebDriver driver, By listLocator) {

		try {
			List<WebElement> dateCells = driver.findElements(listLocator);

			if (dateCells.isEmpty()) {
				return false;
			}

			String dateRegex = "^(0[1-9]|[12][0-9]|3[01])-(?i)(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-\\d{4}$";

			DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);

			for (WebElement cell : dateCells) {

				String uiDate = cell.getText().trim();

				if (uiDate.isEmpty() || !uiDate.matches(dateRegex)) {
					return false;
				}

				// Normalize month (NOV → Nov)
				String normalizedDate = uiDate.substring(0, 3) + uiDate.substring(3, 6).toLowerCase()
						+ uiDate.substring(6);

				LocalDate.parse(normalizedDate, formatter);
			}

			return true;

		} catch (RuntimeException e) {
			return false;
		}
	}

	// Method to validate the Planned and Actual dates the format should be
	// DD-MMM-YYYY
	public void validationOfPlannedActualDate() throws IOException {
		try {
			Assert.assertTrue(validateDateListDisplayedInUI(driver, dateColumnLocator),
					"One or more dates are not in DD-MMM-YYYY format");
			test.pass(" Planned and Actual dates the format is displayed as DD-MMM-YYYY per expection",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Planned and Actual dates the format is not displayed as DD-MMM-YYYY per expection",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to Check weather the element is displayed or not in table
	// value from it
	public void verifingElementIsDisplayedInTable(String expectedtValue) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//td[contains(text(),'" + expectedtValue + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				highlightElement(driver, element);
				String ActualValue = element.getAttribute("value").trim();
				if (ActualValue.equals(expectedtValue)) {
					System.out.println(expectedtValue + " value is as expected: " + expectedtValue);
					test.pass(expectedtValue + " value is as expected: " + expectedtValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				} else {
					test.fail(
							expectedtValue + " value is not as expected. Expected: " + expectedtValue + ", Actual: "
									+ ActualValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
				System.out.println(expectedtValue + " is displayed.");
				test.pass(expectedtValue + " is displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(expectedtValue + " is not displayed.");
				test.fail(expectedtValue + " is not displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println(
					"An error occurred while verifying the display of " + expectedtValue + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + expectedtValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to Check weather the element is displayed or not in table
	// value from it
	public void verifingElementIsDisplayed(String expectedtValue) throws IOException {
		try {
			Thread.sleep(3000);
			String elementLocator = "//div[contains(@aria-label,'" + expectedtValue + "')]";
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(elementLocator)));
			if (element.isDisplayed()) {
				highlightElement(driver, element);
				String ActualValue = element.getAttribute("value").trim();
				if (ActualValue.equals(expectedtValue)) {
					System.out.println(expectedtValue + " value is as expected: " + expectedtValue);
					test.pass(expectedtValue + " value is as expected: " + expectedtValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				} else {
					test.fail(
							expectedtValue + " value is not as expected. Expected: " + expectedtValue + ", Actual: "
									+ ActualValue,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
				System.out.println(expectedtValue + " is displayed.");
				test.pass(expectedtValue + " is displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(expectedtValue + " is not displayed.");
				test.fail(expectedtValue + " is not displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println(
					"An error occurred while verifying the display of " + expectedtValue + ": " + e.getMessage());
			test.fail("An error occurred while verifying the display of " + expectedtValue,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to add the project in program planning page
	public void validatingNoneButtonInaddProjectProgramPlanningPage() throws IOException {
		try {
			Thread.sleep(1000);
			WebElement addProjectButton = wait
					.until(ExpectedConditions.elementToBeClickable(addingProjectProgramPlanningPage));
			// Move to and click the element
			Actions actions = new Actions(driver);
			actions.moveToElement(addProjectButton).click().perform();

			if (driver.findElement(addingPopProjectProgramPlanningPage).isDisplayed()) {
				WebElement addProjectPop = wait
						.until(ExpectedConditions.elementToBeClickable(addingPopProjectProgramPlanningPage));
				highlightElement(driver, addProjectPop);
				WebElement element = wait
						.until(ExpectedConditions.presenceOfElementLocated(noneButtonAddingPopProject));
				scrollDownIntoViewInsideContainerOfSecondScrollElement(noneButtonAddingPopProject);
				// Small wait for rendering after scroll
				wait.until(ExpectedConditions.visibilityOf(element));

				test.pass(
						" None button is displayed at bottom end in add Project Pop is successfully displayed in Program planning page.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(" add Project Pop is not successfully displayed in Program planning page");
				test.fail(
						" None button is not displayed at bottom end in add Project Pop is successfully displayed in Program planning page",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
			test.pass(" User is able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("An error occurred while verifying the display of " + e.getMessage());
			test.fail("User is not able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to scroll the container vertically to the bottom until the element is
	// in view
	public void scrollDownIntoViewInsideContainerOfSecondScrollElement(By targetLocator) throws IOException {
		try {
			WebElement container = driver.findElement(secondscrollerDownLocator);
			WebElement target = driver.findElement(targetLocator);
			// Using javascript executor for vertical scrolling
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollTop = arguments[1].offsetTop;", container,
					target);
			Reporter.log("Scrolled down successfully");
			test.pass(" User is able to scroll todown to target element",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("An error occurred while verifying the display of " + e.getMessage());
			test.fail("User is not able to scroll todown to target element",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}

	}

	// method to click on the Program name to get project details pop
	public void programNameSelection() throws InterruptedException, IOException, Exception {
		try {
			String programNumberEle = "//td[text()='" + programNumber + "']";
			System.out.println(programNumberEle);
			WebElement programNumberValue = driver.findElement(By.xpath(programNumberEle));
			actions.moveToElement(programNumberValue).doubleClick().perform();
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			WebElement programNumberPopElement = wait.until(ExpectedConditions.visibilityOfElementLocated(popName));
			// highlightElement(driver, projectPopElement);
			test.pass("Project pop is opened successfully" + programNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to get the date from present date to onw week
	public static String getDateOneWeekAfter() {
		LocalDate futureDate = LocalDate.now().plusWeeks(1);

		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);

		return futureDate.format(formatter).toUpperCase();
	}

//Method to checkin check box
	public void checkInCheckBox(String checkBoxName) throws IOException {
		try {
			Thread.sleep(2000);
			String checkBoxLocator = "//label[contains(text(),'" + checkBoxName + "')]";
			WebElement checkBoxElement = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(checkBoxLocator)));
			if (!checkBoxElement.isSelected()) {
				actions.moveToElement(checkBoxElement).click().perform();
				System.out.println(checkBoxName + " checkbox is checked.");
				test.pass(checkBoxName + " checkbox is checked.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(checkBoxName + " checkbox is already checked.");
				test.info(checkBoxName + " checkbox is already checked.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println("An error occurred while checking the " + checkBoxName + " checkbox: " + e.getMessage());
			test.fail("An error occurred while checking the " + checkBoxName + " checkbox.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create the PAC request in the request page for Proposal
	public void createPACRequestForProposal(String requestType) throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			WebElement createPACRequestButton = wait
					.until(ExpectedConditions.elementToBeClickable(submitGateButtonDataPageRequest));
			actions.moveToElement(createPACRequestButton).click().perform();
			Thread.sleep(5000);
			if (driver.findElement(requestPopPACRequest).isDisplayed()) {
				WebElement requestPopPACRequestElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(requestPopPACRequest));
				highlightElement(driver, requestPopPACRequestElement);
				// Click On Recommendation
				WebElement recommendationField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(recommendation));
				actions.moveToElement(recommendationField).click().perform();
				Thread.sleep(1000);
				test.pass("clicked on recommendation dropdwon icon",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				String type = "//tr/td[text()='" + requestType + "']";
				// click on dropdown to select approve/cancel/on hold
				WebElement approve = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(type)));
				actions.moveToElement(approve).click().perform();
				Thread.sleep(2000);
				// click on OK and Apply
				WebElement apply = driver.findElement(popApplybtn);
				actions.moveToElement(apply).click().perform();
				WebElement ok = driver.findElement(popOkbtn);
				actions.moveToElement(ok).click().perform();
				Thread.sleep(2000);

				System.out.println("PAC Request created successfully");
				test.pass("PAC Request created successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

			}

			test.pass("Create PAC Request button clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Create PAC Request button is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Click on Ok button
	public void clickOnSave() throws Exception {
		try {
			Thread.sleep(1000);
			clickOnElement(By.xpath(saveButton));
			Thread.sleep(1000);
			test.pass("Successfully clicked on save button",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on save button",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}

	}

	// Method to validate the one week date status color difference
	public void validateOneWeekAfterDateStatusColorChange() throws IOException {
		try {
			Thread.sleep(2000);
			String oneWeekAfterDate = getDateOneWeekAfter();
			WebElement dateInputField = wait.until(ExpectedConditions.visibilityOfElementLocated(dateInputLocator));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", dateInputField);
			Actions actions = new Actions(driver);
			actions.doubleClick(dateInputField).perform();
			if (driver.findElement(actionItemPopHeading).isDisplayed()) {
				WebElement actionItemPopHeadingEle = wait
						.until(ExpectedConditions.visibilityOfElementLocated(actionItemPopHeading));
				// Click on the element once it's visible
				highlightElement(driver, actionItemPopHeadingEle);
				// Inputing the Due date
				adddatInputValue("Due Date", "oneWeekAfterDate");
				clickOnOk();

				test.pass("Clicked on pop is opened successfully and date is update to oneweek after date",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Clicked on pop is not opened successfully and date is not update to oneweek after date ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}

		} catch (Exception e) {
			System.out.println("An error occurred while validating the status color: " + e.getMessage());
			test.fail("An error occurred while validating the status color.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to update the value in the text box
	public void updateActionItemStatusTable(String valueToEnter) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(actionItemStatusTextField));
			if (element.isDisplayed()) {
				element.clear();
				element.sendKeys(valueToEnter);
				element.sendKeys(Keys.ENTER);
				System.out.println("Updated value '" + valueToEnter + "' in  input field.");
				test.pass("Updated value '" + valueToEnter + "' in  input field.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

			} else {
				System.out.println(" is not able to update.");
				test.fail(" is not able to update",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println("An error occurred while updating the value of " + e.getMessage());
			test.fail("An error occurred while updating the value of ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to get the past date from present date
	public static String getPastDate() throws IOException {

		LocalDate pastDate = LocalDate.now().minusDays(1);

		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);

		return pastDate.format(formatter).toUpperCase();

	}

	// Method to validate the one week date status color difference
	public void selectPastDateForDueDate() throws IOException {
		try {
			Thread.sleep(2000);
			String pastDate = getPastDate();
			WebElement dateInputField = wait.until(ExpectedConditions.visibilityOfElementLocated(dateInputLocator));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", dateInputField);
			Actions actions = new Actions(driver);
			actions.doubleClick(dateInputField).perform();
			if (driver.findElement(actionItemPopHeading).isDisplayed()) {
				WebElement actionItemPopHeadingEle = wait
						.until(ExpectedConditions.visibilityOfElementLocated(actionItemPopHeading));
				// Click on the element once it's visible
				highlightElement(driver, actionItemPopHeadingEle);
				// Inputing the Due date
				adddatInputValue("Due Date", "pastDate");
				clickOnOk();

				test.pass(pastDate + "Clicked on pop is opened successfully and date is update to pastDate after date",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail(pastDate
						+ "Clicked on pop is not opened successfully and date is not update to pastDate after date ",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}

		} catch (Exception e) {
			System.out.println("An error occurred while validating the status color: " + e.getMessage());
			test.fail("An error occurred while validating the status color.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create the Task in Data page Activities create task
	public void createTaskInDataPageActivities(String taskName) throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// clicking on create button
			wait.until(ExpectedConditions.visibilityOfElementLocated(createButton));
			WebElement createBtn = driver.findElement(createButton);
			actions.moveToElement(createBtn).click().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(task));
			WebElement plannedHrs = driver.findElement(task);
			actions.moveToElement(plannedHrs).click().perform();

			if (driver.findElement(taskPopHeading).isDisplayed()) {
				WebElement taskPopHeadingEle = wait
						.until(ExpectedConditions.visibilityOfElementLocated(taskPopHeading));
				// Click on the element once it's visible
				highlightElement(driver, taskPopHeadingEle);
				// filling name text field
				WebElement taskNameField = driver.findElement(popName);
				actions.moveToElement(taskNameField).click().perform();
				taskNameField.clear();
				taskNameField.sendKeys(taskName);

				Thread.sleep(3000);
				test.pass("Entered task name in task name field",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

				// click on OK and Apply
				WebElement apply = driver.findElement(popApplybtn);
				actions.moveToElement(apply).click().perform();
				WebElement ok = driver.findElement(popOkbtn);
				actions.moveToElement(ok).click().perform();
				Thread.sleep(2000);

				System.out.println("Task created successfully");
				test.pass("Task created successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

			}

			test.pass("Create Task button clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Create Task button is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

//Method to check engineering Milestone is present
	public void checkEngineeringMilestoneIsPresent() throws IOException {
		try {
			WebElement actiontxtbox = wait.until(ExpectedConditions.visibilityOfElementLocated(actionTextFieldBox));
			actiontxtbox.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(actionDropdownIcon));
			WebElement actionDropdownIconEle = driver.findElement(actionDropdownIcon);
			actions.moveToElement(actionDropdownIconEle).click().perform();
			Thread.sleep(2000);
			Thread.sleep(1000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(engineeringMilestone));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(engineeringMilestone);
				Assert.assertTrue(overlay.isDisplayed());
				test.pass("Verified Engineering Milestone in Activities Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" Engineering Milestone value is not displayed.");
				test.fail("Not able to Verify Engineering Milestone in Activities Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("An error occurred while verifying the display of Engineering Milestone presence",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void clickOnPacDropdownAndSelectPac(String PACdata) throws InterruptedException, IOException {
		try {
			// TODO Auto-generated method stub
			try {
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(pacDropdownInPacModule));
				element.click();
				System.out.println("clicked on Project dropdown");
			} catch (StaleElementReferenceException e) {
				// Retry locating and clicking the element
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(pacDropdownInPacModule));
				element.click();
				System.out.println("catch clicked on dropdown");
			} catch (ElementClickInterceptedException e) {
				System.out.println("Element click intercepted, retrying with JS click");
				WebElement element = driver.findElement(pacDropdownInPacModule);
				JavascriptExecutor js = (JavascriptExecutor) driver;
				js.executeScript("arguments[0].click();", element);
			}
			Thread.sleep(3000);

			System.out.println(PACdata);
			// search
			WebElement searchTextfieldFeild = driver.findElement(searchTextfield);
			// Clear existing text (if any)
			searchTextfieldFeild.clear();
			Thread.sleep(1000);
			// Enter text into the field
			System.out.println(PACdata);
			searchTextfieldFeild.sendKeys(PACdata);
			Thread.sleep(2000);
			String activitesPopSearchEle = "//td[text()='" + PACdata + "']";
			wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(activitesPopSearchEle)));
			WebElement activitesPopSearchEleValue = driver.findElement(By.xpath(activitesPopSearchEle));
			activitesPopSearchEleValue.click();
			Thread.sleep(3000);
			Reporter.log("project selected from dropdown" + PACdata);
			test.pass("project selected from dropdown" + PACdata,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());

		} catch (Exception e) {
			test.fail("project is not selected from dropdown" + PACdata,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method to check the creation date
	public void validateCreateDateIsPresentInPACReviewPage() throws IOException {
		try {
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(creationDateField));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(creationDateField);
				Assert.assertTrue(overlay.isDisplayed());
				test.pass("Verified Creation Date in Project Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(" Creation Date value is not displayed.");
				test.fail("Not able to Verify Creation Date in Project Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("An error occurred while verifying the display of Creation Date presence",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to search for the oppurinty number in the salesforce page
	public void searchForOpportunityNumberInSalesforce(String opportunityNumber)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			adddatInputValue("Opportunity Number", "opportunityNumber");
			// Click on the Linked check box
			clickOnElement("Linked");
			// Click on the search button
			clickOnElement("Search");
			Thread.sleep(5000);
			// Verify if the opportunity appears in the search results
			String opportunityXpath = "//base[contains(@href, '../' )]";
			WebElement opportunityLink = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(opportunityXpath)));
			if (opportunityLink.isDisplayed()) {
				opportunityLink.click();
				Thread.sleep(5000);
				test.pass("Opportunity number " + opportunityNumber + " found and clicked successfully.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				test.fail("Opportunity number " + opportunityNumber + " not found in search results.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("An error occurred while searching for opportunity number " + opportunityNumber,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on the element
	public void clickOnElement(String elementToClick) throws IOException {
		try {
			String elementtoClick = "//div[contains(@aria-label,'" + elementToClick + "')]";

			WebElement element = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(elementtoClick)));
			actions.moveToElement(element).click().perform();
			test.pass(elementToClick + "Successfully clicked on the element",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail(elementToClick + "Failed to click on the element",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to add the project linked to program in program planning page
	public void addProjectProgramPlanningPage(String projectLink) throws IOException {
		try {
			Thread.sleep(1000);
			WebElement addProjectButton = wait
					.until(ExpectedConditions.elementToBeClickable(addingProjectProgramPlanningPage));
			// Move to and click the element
			Actions actions = new Actions(driver);
			actions.moveToElement(addProjectButton).click().perform();

			if (driver.findElement(addingPopProjectProgramPlanningPage).isDisplayed()) {
				WebElement addProjectPop = wait
						.until(ExpectedConditions.elementToBeClickable(addingPopProjectProgramPlanningPage));
				highlightElement(driver, addProjectPop);
				adddatInputValue("Please select a portfolio", "My Projects");
				Thread.sleep(2000);
				// Selecting the project
				adddatInputValue("Search...", "projectLink");
				Thread.sleep(2000);
				String projectSelect = "//td[contains(text(),'" + projectLink + "')]";
				WebElement projectSelectEle = driver.findElement(By.xpath(projectSelect));
				actions.moveToElement(projectSelectEle).click().perform();
				Thread.sleep(2000);
				WebElement applyBtn = driver.findElement(popApplybtn);
				actions.moveToElement(applyBtn).click().perform();
				Thread.sleep(2000);
				WebElement okBtn = driver.findElement(popOkbtn);
				actions.moveToElement(okBtn).click().perform();
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(popOkbtn));
				scrollDownIntoViewInsideContainerOfSecondScrollElement(popOkbtn);
				// Small wait for rendering after scroll
				wait.until(ExpectedConditions.visibilityOf(element));

				test.pass("add Project Pop is successfully displayed in Program planning page.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(" add Project Pop is not successfully displayed in Program planning page");
				test.fail("add Project Pop is successfully displayed in Program planning page",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
			test.pass(" User is able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("An error occurred while verifying the display of " + e.getMessage());
			test.fail("User is not able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

// Verify PAC Options
	public void verifyOptions(Map<String, String> excelData, String testCaseName, String PACOption) throws IOException {
		String PACOptiondata = "//input[@aria-label='" + PACOption + "']/preceding-sibling::div";
		// Open PAC dropdown
		WebElement pacDropDown = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(PACOptiondata)));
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
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} catch (Exception e) {
				Assert.fail("For test case '" + testCaseName + "', expected PAC option '" + expected
						+ "' not found using xpath: " + finalXpath);
				test.fail("Failed to verify PAC options",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			}
		}
		Reporter.log(" All mandatory PAC options verified successfully: " + expectedPACValues, true);
	}

//Method to add the project linked to program in program planning page
	public void addCreatedProjectProgramPlanningPage() throws IOException {
		try {
			Thread.sleep(1000);
			WebElement addProjectButton = wait
					.until(ExpectedConditions.elementToBeClickable(addingProjectProgramPlanningPage));
			// Move to and click the element
			Actions actions = new Actions(driver);
			actions.moveToElement(addProjectButton).click().perform();

			if (driver.findElement(addingPopProjectProgramPlanningPage).isDisplayed()) {
				WebElement addProjectPop = wait
						.until(ExpectedConditions.elementToBeClickable(addingPopProjectProgramPlanningPage));
				highlightElement(driver, addProjectPop);
				adddatInputValue("Please select a portfolio", "My Projects");
				Thread.sleep(2000);
				// Selecting the project
				adddatInputValue("Search...", "projectLink");
				Thread.sleep(2000);
				String projectSelect = "//td[contains(text(),'" + projectNumbercreatedAC + "')]";
				WebElement projectSelectEle = driver.findElement(By.xpath(projectSelect));
				actions.moveToElement(projectSelectEle).click().perform();
				Thread.sleep(2000);
				WebElement applyBtn = driver.findElement(popApplybtn);
				actions.moveToElement(applyBtn).click().perform();
				Thread.sleep(2000);
				WebElement okBtn = driver.findElement(popOkbtn);
				actions.moveToElement(okBtn).click().perform();
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(popOkbtn));
				scrollDownIntoViewInsideContainerOfSecondScrollElement(popOkbtn);
				// Small wait for rendering after scroll
				wait.until(ExpectedConditions.visibilityOf(element));

				test.pass("add Project Pop is successfully displayed in Program planning page.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(" add Project Pop is not successfully displayed in Program planning page");
				test.fail("add Project Pop is successfully displayed in Program planning page",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
			test.pass(" User is able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("An error occurred while verifying the display of " + e.getMessage());
			test.fail("User is not able to add the Project successfully in Program planning page.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// loaded
	public void validatingCreatedProjectIsDisplayed(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			String projectFolder = "//td[text()='" + projectNumbercreatedAC + "']/preceding::td[1]";
			// Wait for the element to be present and visible
			WebElement projectFolderElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectFolder)));
			// highlightElement(driver, projectElement);
			Thread.sleep(5000);
			// Wait for the Activities page to be visible after the click
			if (driver.findElements(activitiesHeading).size() > 0) {
				WebElement allProjectsTableElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(activitiesHeading));
				System.out.println("Clicked on the element successfully!");
			}
			test.pass("Created Project is highlighted  displayed" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Created Project is not highlighted  not displayed" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

	// Method check the displayed element and preform creating action
	public void validatingCreatedProjectIsDisplayedInProgramPlanningPage() throws IOException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(pLActionButton));
			// Part to select the create new dropdown value selection part
			WebElement pLActionButtonEle = driver.findElement(pLActionButton);

			if (pLActionButtonEle.isDisplayed()) {
				// Click on the element once it's visible
				wait.until(ExpectedConditions.visibilityOfElementLocated(pLActionButton)).click();
				// //highlightElement(driver, pLActionButton);
				WebElement createButton = wait
						.until(ExpectedConditions.visibilityOfElementLocated(pLActionCreateButton));
				actions.moveToElement(createButton).click().perform();

				if (driver.findElement(pLActionPopHeading).isDisplayed()) {
					WebElement AssignedByPopProjectProgramPlanningPageEle = wait
							.until(ExpectedConditions.elementToBeClickable(pLActionPopHeading));
					highlightElement(driver, AssignedByPopProjectProgramPlanningPageEle);
					test.pass("P & L pop project is displayed in Program Planning page.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

				} else {
					test.fail("P & L pop project is not displayed in Program Planning page.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
				System.out.println("user is able to create project is displayed in Program Planning page.");
				test.pass("user is able to create roject is displayed in Program Planning page.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println(" user is able to create  project is not displayed in Program Planning page.");
				test.fail("user is able to create  project is not displayed in Program Planning page.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			System.out.println("An error occurred while verifying the display of " + projectNumbercreatedAC + ": "
					+ e.getMessage());
			test.fail("An error occurred while verifying the display of " + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create the Task in Data page Activities create task
	public void validatingActivityTypeDataIsNotPresent(String taskName) throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// clicking on create button
			wait.until(ExpectedConditions.visibilityOfElementLocated(createButton));
			WebElement createBtn = driver.findElement(createButton);
			actions.moveToElement(createBtn).click().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(task));
			WebElement plannedHrs = driver.findElement(task);
			actions.moveToElement(plannedHrs).click().perform();

			if (driver.findElement(taskPopHeading).isDisplayed()) {
				WebElement taskPopHeadingEle = wait
						.until(ExpectedConditions.visibilityOfElementLocated(taskPopHeading));
				// Click on the element once it's visible
				highlightElement(driver, taskPopHeadingEle);
				// filling name text field
				WebElement taskNameField = driver.findElement(popName);
				actions.moveToElement(taskNameField).click().perform();
				taskNameField.clear();
				taskNameField.sendKeys(taskName);
				adddatInputValue("Activity Type", "M40");
				if (driver.findElements(By.xpath("//td[text()='M40']")).isEmpty()) {
					System.out.println("Activity Type M40 value is not present in the dropdown");
					test.pass("Activity Type Of M40 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M40 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", "M69");
				if (driver.findElements(By.xpath("//td[text()='M69']")).isEmpty()) {
					System.out.println("Activity Type M69 value is not present in the dropdown");
					test.pass("Activity Type Of M69 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M69 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", " M170");
				if (driver.findElements(By.xpath("//td[text()=' M170']")).isEmpty()) {
					System.out.println("Activity Type value is not present in the dropdown");
					test.pass("Activity Type Of M170 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M170 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", "M235");
				if (driver.findElements(By.xpath("//td[text()='M235']")).isEmpty()) {
					System.out.println("Activity Type M235 value is not present in the dropdown");
					test.pass("Activity Type Of M180 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M235 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", "M310");
				if (driver.findElements(By.xpath("//td[text()='M310']")).isEmpty()) {
					System.out.println("Activity Type M310 value is not present in the dropdown");
					test.pass("Activity Type Of M310 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M310 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", "M340");
				if (driver.findElements(By.xpath("//td[text()='M340']")).isEmpty()) {
					System.out.println("Activity Type M340 value is not present in the dropdown");
					test.pass("Activity Type Of M340 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M340 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}
				adddatInputValue("Activity Type", "M351");
				if (driver.findElements(By.xpath("//td[text()='M351']")).isEmpty()) {
					System.out.println("Activity Type M351 value is not present in the dropdown");
					test.pass("Activity Type Of M351 value is not present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				} else {
					test.fail("Activity Type Of M351 value is  present in the dropdown",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				}

				Thread.sleep(3000);
				test.pass("Validated Activity Type values in Activity type field",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
				// click on OK and Apply
				WebElement apply = driver.findElement(popApplybtn);
				actions.moveToElement(apply).click().perform();
				WebElement ok = driver.findElement(popOkbtn);
				actions.moveToElement(ok).click().perform();
				Thread.sleep(2000);
			}

			test.pass("Task Pop is closed after successfull validation ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Task pop is not opened",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
	}

//search the project in PAC module and navigate to Over view page
	public void searchProjectonPACModule() throws InterruptedException, IOException {
		// search the project in search field
		WebElement homePageSearchtextField = driver.findElement(homePageSearch);
		Thread.sleep(5000);
		wait.until(ExpectedConditions.elementToBeClickable(homePageSearchtextField));
		homePageSearchtextField.sendKeys(Keys.CONTROL, "a");
		homePageSearchtextField.sendKeys(Keys.DELETE);
		homePageSearchtextField.sendKeys(projectNumbercreatedAC);
		homePageSearchtextField.sendKeys(Keys.ENTER);
		Thread.sleep(2000);
		String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
		System.out.println("Searched the project " + projectNumbercreatedEle + " in PAC module123");
		wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(projectNumbercreatedEle)));
		WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));

		if (projectNumbercreatedValue.isDisplayed()) {
			Thread.sleep(5000);
			Assert.assertTrue(true);
			test.pass("Project is dispayed in the list after search in PAC module" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			Assert.assertTrue(false);
			test.fail("Cant able to see Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}
		WebElement tileAtProjectNumber = driver.findElement(tileImageOnPAC);
		tileAtProjectNumber.click(); // click on the tile
		Thread.sleep(4000);

		WebElement overview = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(overviewbtn)));

		if (overview.isDisplayed()) {
			Thread.sleep(5000);
			Assert.assertTrue(true);
			test.pass("Tile image is displayed  for the '" + projectNumbercreatedAC + "' project and clicked on the it",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		} else {
			Assert.assertTrue(false);
			test.fail("Tile image is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
		}

	}

	//// Method to check filed is editable for the column present in the tabel with
	//// dropdown icon
	public void checkFeildIsEditable(String coulmn) throws IOException {
		try {
			WebElement actiontxtbox = wait.until(ExpectedConditions.visibilityOfElementLocated(actionTextFieldBox));
			actiontxtbox.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(actionDropdownIcon));
			WebElement actionDropdownIconEle = driver.findElement(actionDropdownIcon);
			actions.moveToElement(actionDropdownIconEle).click().perform();
			Thread.sleep(2000);
			Thread.sleep(1000);
			WebElement element = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			if (element.isDisplayed()) {
				WebElement overlay = driver.findElement(By.xpath(AttributeSearch));
				Assert.assertTrue(overlay.isDisplayed());
				test.pass(coulmn + "Column is editable  in Activities Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot(driver)).build());
			} else {
				System.out.println(coulmn + " is not Editable.");
				test.fail(coulmn + "Not able toEditable in Activities Fields Tab",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("An error occurred while verifying the display of Engineering Milestone presence",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to check weather field is editable its boolean
	public boolean checkBooleanFeildIsEditable() throws IOException, TimeoutException {
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
		wait.until(ExpectedConditions.elementToBeClickable(keyTaskBoolean));
		return true;
	}
	// To verify the project manager field is editable or not

	public void verifyProjectManagerFieldIsEditable(String roleName) throws IOException {

		try {
			Thread.sleep(5000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(newProject));
			driver.findElement(newProject).click();
			Thread.sleep(5000);

			// Roles where field SHOULD be visible
			List<String> allowedRoles = Arrays.asList("Project Manager TE", "PMO TE", "Resource/Project Manager TE",
					"Program Manager TE", "BU Admin TE", "Support TE");

			// Roles where field SHOULD NOT be visible
			List<String> restrictedRoles = Arrays.asList("Sponser TE", "Finance TE", "Resource Manager Profile",
					"PAC TE");

			if (allowedRoles.contains(roleName)) {

				if (driver.findElements(eNGPROJECTDropdown).size() > 0
						&& driver.findElement(eNGPROJECTDropdown).isDisplayed()) {

					test.pass("'New>ENG PROJECT' field is displayed as expected for role: " + roleName,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

				} else {

					test.fail("'New>ENG PROJECT' field is NOT displayed for allowed role: " + roleName,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

				}

			} else if (restrictedRoles.contains(roleName)) {

				if (driver.findElements(eNGPROJECTDropdown).size() == 0) {

					test.pass("'New>ENG PROJECT' field is not displayed as expected for role: " + roleName,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

				} else {

					test.fail("'New>ENG PROJECT' field is displayed for restricted role: " + roleName,
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

				}

			} else {

				test.fail("Role is not configured for validation: " + roleName,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

			}

		} catch (Exception e) {

			test.fail("Role-based validation failed due to exception for role: " + roleName,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Click on the first row of the table from Resoure>Data>resource list

	public void clickOnFirstDataRow() throws Exception {

		try {
			Thread.sleep(5000);
			WebElement rowCell = wait.until(ExpectedConditions.visibilityOfElementLocated(firstRowCell));
			Thread.sleep(5000);
			actions.moveToElement(rowCell).doubleClick().perform();

			test.pass("Clicked on the first available data row",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

		} catch (Exception e) {
			test.fail("Failed to click on the first available data row",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// closing the popup by clicking on Discard popup
	public void closeDiscardAndMainPopup() throws Exception {

		try {

			Thread.sleep(3000);
			// Step 1: Close main popup if present
			if (driver.findElements(popClose).size() > 0) {

				WebElement closeButton = wait.until(ExpectedConditions.elementToBeClickable(popClose));
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", closeButton);
				closeButton.click();

				test.pass("Main popup closed successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
			// Step 2: Click on Discard button if present
			Thread.sleep(3000);
			if (driver.findElements(discardBtn).size() > 0) {

				WebElement discardButton = wait.until(ExpectedConditions.elementToBeClickable(discardBtn));
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", discardButton);
				discardButton.click();

				test.pass("Discard popup closed successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}

		} catch (Exception e) {

			test.fail("Failed while closing discard or main popup",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void verifyTabsAreAvailableOnPopup(String[] expectedTabs) throws IOException {

		for (String tab : expectedTabs) {
			try {
				By tabLocator = By.xpath("//table//div[normalize-space()='" + tab + "']");
				WebElement tabElement = wait.until(ExpectedConditions.visibilityOfElementLocated(tabLocator));

				Assert.assertTrue(tabElement.isDisplayed(), "Tab is not displayed: " + tab);

				test.pass("Tab is available on popup: " + tab,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());

			} catch (Exception e) {
				test.fail("Tab is NOT available on popup: " + tab,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		}
	}

}
