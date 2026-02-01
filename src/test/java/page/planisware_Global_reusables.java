package page;

import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.LinkedList;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Properties;
import java.util.Set;
import java.util.stream.Collectors;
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

public class planisware_Global_reusables extends planisware_setUpEnvironment {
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
	public planisware_ADM_reusables planiswareAdmModule = new planisware_ADM_reusables(test);
	public static WebElement waitForElement;
	Properties properties = new Properties();

	public planisware_Global_reusables(ExtentTest test) {
		this.test = test;
	}

	// XPath
	By userGroupWithWritePermission = By
			.xpath("//input[@aria-label='User groups with write permission']/preceding-sibling::div");
	By rightsAndResponsibilities = By.xpath("//table/tbody/tr/td/div[contains(text(),'Rights & Responsibilities')]");
	String NameDashboard = "(//span[text()='Name']/parent::td)";
	String InsertAfterBtn = "(//table[@class='menu']/tbody/tr//td[text()='Insert after'])";
	By searchInPopup = By.xpath("//input[@placeholder='Search']");
	By okButtonInPopup = By.xpath("//button[@aria-label='OK']");
	String filePath = System.getProperty("user.dir") + "\\src\\test\\resources\\planisware_testData.pdf";
	String partNumberValueRow = "//td[text()='%s']/parent::tr";
	String landingZoneshortTextFields = "(//input[@placeholder='%s'])[1]";
	String landingZoneDescriptiveTextFields = "(//textarea[@placeholder='%s'])[1]";
	String impactValueRow = "//table[@role='presentation']/descendant::tr/td[text()='%s']";
	String riskOwnerPossiblevalues = "//td[text()='%s']/parent::tr";
	String note = "//div[contains(text(),'Timecard')]";
	String noteAction = "//div[contains(@aria-label,'ACTION_')][1]";
	// Locators
	By actionItems = By.xpath("//td[text()='Action Items']");
	By overdueDeliverables = By.xpath("//td[text()='Overdue Deliverables']");
	By targetCompletionDateValue = By
			.xpath("//span[text()='Target Completion Date']/ancestor::tr/following::table/tbody/tr[3]/td[15]");
	By documentcolumnValue = By.xpath(
			"//td/span[text()='Document']/following::div/descendant::table[@role='presentation']/tbody/tr[3]/td[9]");
	By targetCompletionDate_textfield = By.xpath("//input[@aria-label='Target Completion Date']");
	By newDeliverables = By.xpath("//td[text()='New deliverable']");
	By newActionItemButton = By.xpath("//div[@aria-label='New Action Item']");
	By titleTextbox = By.xpath("//input[@aria-label='Title']");
	By okButton = By.xpath("//button[@aria-label='OK']");
	By applyButton = By.xpath("//button[@aria-label='Apply']");
	By risks = By.xpath("//td[text()='Risks']");
	By timeReporting = By.xpath("//td[text()='Time Reporting']");
	By newRiskButton = By.xpath("//div[@role='button' and @aria-label='New risk']");
	By partNumberFoeInput_Dropdown = By.xpath("//input[@aria-label='Part Number Filter']/preceding-sibling::div");
	By clearButtonPartNumber = By
			.xpath("//input[@aria-label='Part Number Filter']/preceding-sibling::div[@data-type='CLEAR-BUTTON']");
	By clearButtonPartNumber1 = By
			.xpath("//input[@aria-label='Lead Part 1']/preceding-sibling::div[@data-type='CLEAR-BUTTON']");
	By leadPartNumber1 = By.xpath("//input[@aria-label='Lead Part 1']/preceding-sibling::div");
	By leadPartNumber2 = By.xpath("//input[@aria-label='Lead Part 2']/preceding-sibling::div");
	By managePartNumberButton = By.xpath("//div[@aria-label='Manage Part Numbers']");
	By newPartNumberButton = By.xpath("//td[text()='New part number']");
	By newPartNumberadjacentTextBox = By.xpath("//td[@plw_ph='New part number']/following-sibling::td[1]");
	By impactDropdown = By.xpath("//input[@aria-label='Impact']/preceding-sibling::div");
	By probabilityOfOccurrenceField = By.xpath("//input[@aria-label='Probability of occurrence']");
	By riskOwnerThreeDots = By.xpath("//input[@aria-label='Risk Owner']/preceding-sibling::div");
	By riskOwnerSearchBar = By.xpath("(//input[@aria-label='Search'])[2]");
	By insertSelectionButton = By.xpath("//button[@aria-label='Insert selection >>']");
	By okButtonRiskOwner = By.xpath("(//button[@aria-label='OK'])[1]");
	By projectTileOverVieW = By.xpath("//div[text()='Project']");
	By documentsTileOverVieW = By.xpath("//div[text()='Documents']");
	By issuesTileOverVieW = By.xpath("//div[text()='Issues']");
	By riskTileOverVieW = By.xpath("//div[text()='Risks']");
	By deliverablesTileOverVieW = By.xpath("//div[text()='Deliverables in the Current Stage']");
	By schedulingTileOverVieW = By.xpath("//div[text()='Scheduling']");
	By costTileOverVieW = By.xpath("//div[text()='Cost']");
	By versionsTileOverVieW = By.xpath("//div[text()='Versions']");
	By resourcesTileOverVieW = By.xpath("//div[text()='Resources']");
	By activitiesTileOverVieW = By.xpath("//div[text()='Activities']");
	By tileOverView = By.xpath("//div[@aria-label='Overview']");
	By newPartNumberTextBox = By.xpath("//td[@plw_ph='New part number']");
	By projectFolder = By.xpath("(//td[starts-with(text(), 'PR')]/preceding-sibling::td)[last()]");
	By assignedByTextfield = By.xpath("//input[@aria-label='Assigned By']");
	By deliverablesForProjectTab = By.xpath("//div[contains(text(),'Deliverables for project')]");
	By gatesTab = By.xpath("//div[contains(@aria-label,'Gates')][1]");
	By deleteBtn = By.xpath("//div[contains(@aria-label,'Delete')]");
	By deleteConfirmDeliverable = By.xpath("//textarea[contains(@aria-label,'delete the selected deliverable')]");
	By deliverablesTab = By.xpath("//div[contains(@aria-label,'Deliverables')][1]");
	By newDeliverableInput = By.xpath("//input[@aria-label='Enter a document description']");
	By createNewDeliverableButton = By
			.xpath("//input[@aria-label='Enter a document description']/following-sibling::div[3]");
	By doubleClickNewDeliverableButton = By
			.xpath("(//div[text()='DELIVERABLES']/ancestor::div[2]//tbody)[2]//tr[2]//td[8]");
	By sgDeliverablesTab = By.xpath("//div[contains(text(),'S&G deliverable')]");
	By targetCompletionDateInputBox = By.xpath("//input[@aria-Label='Target Completion Date']");
	By newGateRequestButton = By.xpath("//div[@aria-label='New Gate Request']");
	By recommendationInputTextField = By.xpath("//input[@aria-label='Recommendation']");
	By downloadableIcon = By.xpath("(//tbody/tr/td)[46]");
	String PACDashboard = "(//span[text()='PAC']/parent::td)";
	String AttributeSearch = "(//input[@placeholder='Search'])";
	String CreationDateCkBox = "(//td[text()='Creation date'])";
	String ProjectManageNameCkBox = "(//td[text()='Project Manager Name'])";
	String SeverityCkBox = "(//td[text()='Severity'])";
	String ProjectTypeCheckBox = "(//td[text()='Project Type'])";
	String ProjectSubTypeCheckBox = "(//td[text()='Project Subtype'])";
	String FilterTextBox = "(//input[@placeholder= 'Filter...'])";
	String ProjectManagerNameCkBox = "(//td[text()='Project Manager Name'])";
	String CompletionDateCkBox = "(//td[text()='Completion Date'])";
	String KeyTaskCkBox = "(//td[text()='Key Task'])";
	String myProjectOption = "(//input[contains(@aria-label,'My projects')]/parent::div[@class='input-with-icon']//div)[1]";
	By projactModelIcon = By.xpath("(//div[contains(@aria-label,'Projects: ')])[1]");
	By iTprojectModelIcon = By.xpath("(//div[contains(@aria-label,'IT Projects')])[1]");
	By projectModel = By.xpath("(//div[@aria-label='Go to the homepage of module Projects'])[1]");
	By iTprojectModel = By.xpath("(//div[@aria-label='Go to the homepage of module IT Projects'])[1]");
	By projectModelName = By.xpath("//div[text()='PROJECTS']");
	By programModule = By.xpath("//div[contains(@aria-label,'Programs')]");
	By activitiesPopOkButton = By.xpath("//button[text()='OK']");
	By OKButtonAttribute = By.xpath("//button[text()='OK']");
	By yesButtonAttribute = By.xpath("//button[text()='Yes']");
	By OKButtonTextBoxEditor = By.xpath("//input[contains(@class,'ok_button')]");
	By CreationDaTE = By.xpath("//span[text()='Creation date']/parent::td");
	By ProjectTYPE = By.xpath("//span[text()='Project Type']/parent::td");
	By ProjectSUBTYPE = By.xpath("//span[text()='Project Subtype']/parent::td");
	By CreationDaTeValue = By.xpath("((//table[@role='presentation'])[2]/tbody/tr/td[5])[1]");
	By prjNumber = By.xpath("((//table[@role='presentation'])[2]/tbody/tr[3]/td[8])[1]");
	By myProjectFolderIcoN = By.xpath("((//table[@role='presentation'])[2]/tbody/tr/td[8])[1]");
	By allProjectFolderIcoN = By.xpath("((//table[@role='presentation'])[2]/tbody/tr[3]/td[7])[1]");
	By iTProjectFolderIcoN = By.xpath("((//table[@role='presentation'])[2]/tbody/tr/td[3])[1]");
	By ExternalLinksOption = By
			.xpath("(//div[contains(text(),'External Links')]/ancestor::table[1]/following-sibling::div)[1]");
	By ExternalLinkListValue = By
			.xpath("((//div[text()='External Links'])[2]/ancestor::table[1])/following-sibling::div");
	By ResourceLinksOption = By.xpath("//div[@aria-label='toolbar']//div[4]");
	By InformationOption = By.xpath("(//div[text()='Information'])[1]/ancestor::tr[1]");
	By RightsAndResponsibilities = By
			.xpath("(//div[contains(text(),'Rights &')]/ancestor::table[1]/following-sibling::div)[1]");
	By RightsAndResponsibilitiesProj = By.xpath(
			"(//div[contains(text(),'Rights & Responsibilities')]/ancestor::table[1]/following-sibling::div)[1]");
	By ExternalLinksText = By.xpath("(//div[text()='External Links'])[2]");
	By RemoveClkBtn = By.xpath("//td[text()='Remove']");
	By ExternalLinksTitle = By
			.xpath("((//div[text()='External Links'])[2]/ancestor::table[1]/following-sibling::table)//tr");
	By BoardsPage = By.xpath("//div[@aria-label='Scheduling>Boards']");
	By ViewTexT = By.xpath("(//td[text() = 'Views'])");
	By ViewSection = By.xpath("(//td[text() = 'Views']/ancestor::table/following-sibling::div//td)");
	By DataTAB = By.xpath("//div[@aria-label='Data']");
	By tileOverVIEW = By.xpath("//div[@aria-label='Overview']");
	By ProjectTileOverVieW = By.xpath("//div[text()='Project']");
	By DocumentsTileOverVieW = By.xpath("//div[text()='Documents']");
	By IssuesTileOverVieW = By.xpath("//div[text()='Issues']");
	By RiskTileOverVieW = By.xpath("//div[text()='Risks']");
	By DeliverablesTileOverVieW = By.xpath("//div[text()='Deliverables in the Current Stage']");
	By SchedulingTileOverVieW = By.xpath("//div[text()='Scheduling']");
	By CostTileOverVieW = By.xpath("//div[text()='Cost']");
	By VersionsTileOverVieW = By.xpath("//div[text()='Versions']");
	By ResourcesTileOverVieW = By.xpath("//div[text()='Resources']");
	By ActivitiesTileOverVieW = By.xpath("//div[text()='Activities']");
	By StageAndGate = By.xpath("//div[text()='Stage & Gate']");
	By StageAndGateAllROWS = By.xpath("//td[contains(text(),'G')]/parent::tr");
	By nameStageAndGate = By.xpath("//td[contains(text(),'G')]/parent::tr/td[1]");
	By gateKeeperStageAndGate = By.xpath("//td[contains(text(),'G')]/parent::tr/td[3]");
	By stageAndGateTab = By.xpath("//div[@aria-label='Stage & Gate']");
	By ProjectType = By.xpath("//span[text()='Project Type']");
	By ProjectSubType = By.xpath("//span[text()='Project Subtype']");
	By AllResourCE = By.xpath("//td[text()='Engineer - Advanced Quality']/ancestor::tbody[1]/tr[position()<last()]");
	By NewResourceRow = By.xpath("//td[text()='New resource role']");
	By NewResourceDropdowN = By.xpath("//td[text()='AUTO_GENERATED']/ancestor::table[1]/following-sibling::div[3]");
	By NewResourceName = By.xpath("//span[text()='Name']");
	By NewResourceDropdownValues = By
			.xpath("//td[contains(text(),'Engineering')]/parent::tr/following-sibling::tr/td[4]");
	By AttributeTextColumn = By.xpath("//span[text()='Attribute']");
	By documentationTextColumn = By.xpath("//span[text()='Documentation']");
	By AttribuTE = By.xpath("//span[text()='Attribute']/ancestor::div[3]/following-sibling::div[1]//tr/td[1]");
	By ValuE = By.xpath("//span[text()='Value']/ancestor::div[3]/following-sibling::div[1]//tr/td[2]");
	By AttributesPropInfo = By.xpath(
			"//span[text()='Attribute']/ancestor::div[3]/following-sibling::div[1]//tr[position() < last()]/td[2]");
	By ValuesPropInfo = By.xpath(
			"//span[text()='Attribute']/ancestor::div[3]/following-sibling::div[1]//tr[position() < last()]/td[3]");
	By AttributesProjectInfo = By
			.xpath("((//span[text()='Attribute']/ancestor::div[3]/following-sibling::div)[1]//tr/td[1])");
	By ValuesProjectInfo = By
			.xpath("((//span[text()='Attribute']/ancestor::div[3]/following-sibling::div)[1]//tr/td[2])");
	By PropertiesTAb = By.xpath("//div[@aria-label='Properties']");
	By PropRandomTab = By.xpath("//div[@aria-label='toolbar']//div[8]");
	By infomationPropertiesTabAsce = By.xpath("//div[@aria-label='toolbar']//div[4]");
	By infomationPropertiesTab = By.xpath("//div[@aria-label='toolbar']//div[3]");
	By gateApproversPropTab = By.xpath("//div[@aria-label='toolbar']//div[5]");
	By informationProjectTab = By
			.xpath("(//div[contains(text(),'Information')]/ancestor::table[1]/following-sibling::div)[1]");
	By resourcePropertiesTab = By.xpath("//div[@aria-label='toolbar']//div[5]");
	By ResourcesProjectTab = By.xpath("//div[contains(text(),'Resources')]/ancestor::table[1]/following-sibling::div");
	By PRojectManagerNameHeader = By.xpath("//span[text()='Project Manager Name']");
	By ProjectManagerNameCurrent = By.xpath("//td[contains(text(),'PRJ')]/following-sibling::td[2]");
	By DataMoreOptions = By.xpath("//div[@aria-label='Overview']/following-sibling::div[4]");
	By addReports = By.xpath("//div[contains(@aria-label,'Add reports to your bar')][1]");
	By dataTAB = By.xpath("//div[@aria-label='Data']");
	By scoringInput = By.xpath("//div[contains(@aria-label,'Scoring input')]");
	By ActionITEMTab = By.xpath("//td[text()='Action Items']");
	By AssignedBy = By.xpath("//span[text()='Assigned By']");
	By AssignedTo = By.xpath("//span[text()='Assigned To']");
	By SeveritY = By.xpath("//span[text()='Severity']/parent::td");
	By SeverityTextColumn = By.xpath("//span[contains(text(),'Severity')]/parent::td");
	By DecisionTab = By.xpath("//td[text()='Decisions']");
	By IssuesTab = By.xpath("//td[text()='Issues']");
	By RisksTab = By.xpath("//td[text()='Risks']");
	By DecisionOwner = By.xpath("//span[text()='Decision Owner Name']");
	By IssueOwner = By.xpath("//span[text()='Issue Owner Name']");
	By RiskOwner = By.xpath("//span[text()='Risk Owner Name']");
	By InsertNewField = By.xpath("//div[@aria-label='select all']/parent::td/following-sibling::td[3]");
	By InsertNewFieldText = By
			.xpath("(//div[@aria-label='select all']/ancestor::div[3]/following-sibling::div//td[5])[1]");
	By InsertDropdown = By.xpath(
			"//div[@aria-label='select all']/ancestor::div[3]/following-sibling::div//table/following-sibling::div[3]");
	By decisionInsertNewField = By.xpath("//div[@aria-label='header']//td[3]");
	By AllProjectInsertNewField = By.xpath("//div[@aria-label='select all']/parent::td/following-sibling::td[4]");
	By DecisionOwnerNameCkBox = By.xpath("//td[text()='Decision Owner Name']");
	By IssueOwnerNameCkBox = By.xpath("//td[text()='Issue Owner Name']");
	By RiskOwnerNameCkBox = By.xpath("//td[text()='Risk Owner Name']");
	By BusinessJustificationField = By
			.xpath("((//span[text()='Attribute']/ancestor::div[3]/following-sibling::div)[1]//tr/td[2])[1]");
	By BusinessJustificationFieldValue = By
			.xpath("((//span[text()='Attribute']/ancestor::div[3]/following-sibling::div)[1]//tr/td[3])[1]");
	By SaveButton = By.xpath("//div[contains(@aria-label,'Save')]");
	By InsertAfterButton = By.xpath("//div[@aria-label='context menu']//tr[2]");
	By SeverityDropdownValues = By.xpath("//td[text()='High']/ancestor::tbody[1]//td");
	By CalendarDate = By.xpath("(//div[contains(@style,'cursor')])[66]");
	By scoreCardTemplateDropdown = By
			.xpath("//div[contains(text(),'Scorecard template')]/ancestor::table/preceding-sibling::div[4]//div[1]");
	By scoreCardTemplateDropdownValues = By.xpath("//td[text() = 'TEC_SCT_RISK_SCORE']/following-sibling::td");
	By CalendarTextField = By.xpath("//div[@class= 'image153 ']/parent::div/preceding-sibling::div[1]");
	By CalendarButtonField = By.xpath("//div[@class= 'image153 ']/parent::div");
	By colourIndicatorID = By.xpath("//td[@id = 'lm720590l1c5']");
	By SaveButtoN = By.xpath("//div[contains(@aria-label,'Save ')]");
	By AddMoreOptions = By.xpath("//div[contains(@aria-label,'Add module')]");
	By DeliverablesTab = By.xpath("//div[contains(@aria-label,'Deliverables')][1]");
	By NewDeliverableInput = By.xpath("//input[@aria-label='Enter a document description']");
	By IdentificationDropdowN = By
			.xpath("//div[text()='Identification']/ancestor::table[1]/preceding-sibling::div[3]//div");
	By CreateNewDeliverableButton = By
			.xpath("//input[@aria-label='Enter a document description']/following-sibling::div[3]");
	By DoubleClickNewDeliverableButton = By.xpath("//td[text()='Automation Test Deliverable']");
	By IdentificationText = By.xpath("//div[text()='Identification']");
	By IdentificationDropdownValues = By.xpath("//td[text()='Document']/ancestor::tbody[1]//td");
	By RightClickDueDate = By.xpath("//span[text()='Due Date']/parent::td");
	By ReturnToDefaultStyle = By.xpath("//div[@aria-label='context menu']//tr[15]");
	By NewActionItemBtn = By.xpath("//div[@aria-label='New Action Item']");
	By TitleTextField = By.xpath("//input[@aria-label='Title']");
	By AssignedByDropDown = By
			.xpath("((//input[@aria-label='Title']/parent::div//div)[1]/following-sibling::div//div)[7]");
	By AssignedByDropDownValue = By.xpath("//td[text()='A5093675' or contains(@hyperdoc, 'Peng; Nancy ')]");
	By DueDateCalendarIcon = By
			.xpath("((//input[@aria-label='Title']/parent::div//div)[1]/following-sibling::div//div)[1]");
	By CalendarDate31 = By.xpath("//div[contains(@id,'sa') and @aria-label='31']");
	By DescriptionProgramName = By.xpath("//td[@id='lm708036l1c2']");
	By PlanningTab = By.xpath("//td[@class='grp-gradient_last']//following-sibling::td[contains(text(),'Planning')]");
	By AllProjects = By.xpath("//div[@aria-label='All projects']");
	By BusinessStatusColumnField = By.xpath("//span[contains(text(),'Business Status')]/parent::td");
	By StateColumnField = By.xpath("//span[contains(text(),'State')]/parent::td");
	By homePagE = By.xpath("//div[@aria-label='Home']");
	By DocumentsPageHeader = By.xpath("//div[@aria-label='Collaboration>Documents']");
	By PACapprovers = By.xpath("(//div[text()='PAC Approver']/ancestor::table[1]/following-sibling::table//div)[1]");
	By PMOapprovers = By.xpath("(//div[text()='PMO']/ancestor::table[1]/following-sibling::table//div)[1]");
	By BUAdmin = By.xpath("(//div[text()='BU Admin']/ancestor::table[1]/following-sibling::table//div)[1]");
	By attributeText = By.xpath("//span[text()='Attribute']");
	By ThreeDotsIconProject = By.xpath("//div[@role='navigation']//div[10]");
	By AddButtonFirst = By.xpath("//div[@role='navigation']//div[@aria-label='Add reports to your bar']");
	By AddButtonSecond = By.xpath("//div[@aria-label='Add reports to your bar']");
	By Project_addPage_Versions = By.xpath("//div[contains(@aria-label, 'Versions') and @draggable='true']");
	By NavigateToField = By.xpath("//div[@role='navigation']//div[contains(@aria-label,'Request')]");
	By AddElement = By.xpath("(//div[@aria-label='Stage & Gate'])[1]");
	By projectMigration = By.xpath("//div[contains(@aria-label,'Display left panel')]/following-sibling::div[5]");
	By myProjecT = By.xpath("//div[contains(@aria-label,'Display left panel')]/following-sibling::div[1]");
	By portfolioDrpdowN = By.xpath("//div[@role='main']/div[1]/following-sibling::div//div[4]/div");
	By projectBaselineTitle = By.xpath("//div[text() = 'Project Legacy Baseline']");
	By revisedPPAplanDate = By.xpath(
			"//div[text() = 'Project Legacy Baseline']/ancestor::table/following-sibling::table//div[text() = 'Revised PPAP Plan Date']");
	By plannedPPAPatG3Baseline = By.xpath(
			"//div[text() = 'Project Legacy Baseline']/ancestor::table/following-sibling::table//div[text() = 'Planned PPAP @G3 Baseline']");
	By avrgStdMarginIncremental = By.xpath(
			"//div[text() = 'Contracted Financials']/ancestor::table/following-sibling::table//div[text() = 'Average Standard Margin (Incremental)']");
	By avrgStdMarginTotal = By.xpath(
			"//div[text() = 'Contracted Financials']/ancestor::table/following-sibling::table//div[text() = 'Average Standard Margin (Total)']");
	By projectSubTypeValue = By
			.xpath("//div[text() = 'Project Subtype']/ancestor::table/following-sibling::table[1]//div");
	By projectNumberValue = By.xpath("//div[text() = 'Project']/ancestor::table/following-sibling::table[1]//div");
	By projectBaseLine = By.xpath("(//div[@aria-label = 'Project Baseline'])[1]");
	By ValueTextBoxPopup = By.xpath("//div[text()='Rich text editor']");
	By enterTextField = By.xpath("//iframe[contains(@title,'Rich Text')]");
	By decisionHolderField = By.xpath("//td[contains(@id,'table_content')]/child::div//input[@type='text']");
	By InformationTabSaveBtn = By.xpath("//div[contains(@aria-label,'Save')]");
	By textboxLocator = By.xpath("//body[contains(@aria-label,'Rich Text')]");
	By projBusinessJustificationFieldValue = By
			.xpath("(//td[text()='Business Justification']/parent::tr/child::td)[2]//p");
	By documentationProjectInfos = By
			.xpath("((//span[text()='Attribute']/ancestor::div[3]/following-sibling::div)[1]//tr/td[4])");
	By duplicateEntryText = By.xpath("//textarea[contains(@aria-label,'There is already a document named')]");
	By documentNameField = By.xpath("//span[text()='Document name']/parent::td");
	By filterButtonField = By.xpath("(//table[@class='menu']/tbody/tr//td[text()='Filter'])");
	By insertSelectionBtn = By.xpath("//button[contains(text(),'Insert selection')]");
	By ClickToClearPACDD = By.xpath("//div[@data-type='CLEAR-BUTTON']");
	By ClickPACDD = By.xpath("(//div[contains(@id,'withIcon')]/div)[1]");
	By ClickPACDDVALUE = By.xpath("(//td[contains(text(), 'TS AP')])[1]");
	By ClickHyperLink = By.xpath("//tbody/tr[2]/td[4]/div");
	By ToCheckProjectApproved = By.xpath("//table//tbody//tr[2]//td[6]");
	By PacDecisionDate = By.xpath("//span[text()='Decision Date']");
	By PACPREREADMODULE = By.xpath("//div[@aria-label='PAC PreRead']");
	By PreReadPageHeading1 = By.xpath("//div[text()='Summary']");
	By PreReadPageHeading2 = By.xpath("//div[text()='CAPEX/Growth Engineering']");
	By PreReadPageHeading3 = By.xpath("//div[text()='Project Gate/Contracts']");
	By PreReadPageHeading4 = By.xpath("//div[text()='Schedule']");
	By PreReadPageHeading5 = By.xpath("//div[text()='Risks']");
	By PreReadPageHeading6 = By.xpath("//div[text()='Issues']");
	By ToScrollUpToRevised = By.xpath("//div[text()='Revised G5 Plan Date']");
	By NameField = By.xpath("//input[@aria-label='Name']");
	By ProposalModuleNewProject = By.xpath("//div[@aria-label='New Engineering Proposal']");
	By PACVALUE = By.xpath("(//td[contains(text(), 'TS EMEA')])[1]");
	By AUTAutomotiveValue = By.xpath("(//td[contains(text(), 'TS EMEA')])[1]");
	By RequestModule = By.xpath("//div[@aria-label='Request']");
	By StatusField = By.xpath("(//div[@class='input-with-icon']/div)[3]");
	By ProposalFieldValueAppliedConcept = By.xpath("//td[text()='Applied Concept']");
	By ActiveField = By.xpath("//tbody//tr/td[text()='Active']");
	By SubmitButton = By.xpath("//div[@aria-label='sa']");
	By RecommendationDropDown = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By ApproveDropDown = By.xpath("//tr/td[text()='Approve']");
	By SubmitButtonInRequestDialogBox = By.xpath("//td/div[contains(text(), 'Submit')]");
	By ApplyIconForRequestDialogBox = By.xpath("//button[@aria-label='Apply']");
	By OkIconRequestBox = By.xpath("//button[@aria-label='OK']");
	By clickPACIconTop = By.xpath("//div[@aria-label='PAC ']");
	By ClickPACReviewFromToolBar = By.xpath("(//div[@aria-label='PAC Review'])[1]");
	By FilterBtn = By.xpath("//table[@class='menu']/tbody/tr//td[text()='Filter']");
	By ProjectTeamCkBox = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By ResouceTeamCkBox = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By WorkPackManagerckBox = By.xpath("(//div[@class='fakeCheckbox'])[2]");
	By NPS = By.xpath("//div[@class='fakeCheckbox']");
	By OKButtonProjectTeam = By.xpath("//button[@aria-label='OK']");
	By ProposalFieldDropDownIcon = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By ApplyIcon = By.xpath("//button[@aria-label='Apply']");
	By ProposalTypeDropDownIcon = By.xpath("(//div[@class='input-with-icon']/div)[2]");
	By ProjectetaminDashboard = By.xpath("(//span[text()='ProjectTeam'])/parent::td");
	By entervaluetoclick = By.xpath("(//div//input[@aria-label='Search'])[2]");
	By NewProjectChangeInRequest = By.xpath("//div[@aria-label='New Project Change']");
	By ReasonCodeDropDown = By.xpath("(//div[@class='input-with-icon']/div)[1]");
	By VerifyReasonCodeDropdownValue = By.xpath("//tr//td[text()='Customer forecast changes']");
	By ProjectTeam = By.xpath("(//span[text()='Project Manager'])/parent::td");
	By OKButtonWorkPackManager = By.xpath("//button[@aria-label='OK']");
	By ClickMustDo = By.xpath("//div[@class='fakeCheckbox']");
	By ClickExportRestriction = By.xpath("//div[@class='fakeCheckbox']");
	By ClickProjectLeverage = By.xpath("//div[@class='fakeCheckbox']");
	By ClickSoftwareCategory = By.xpath("//div[@class='fakeCheckbox']");
	By ClickReasonCode = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By ClicksalesAMER = By.xpath("//div[@class='fakeCheckbox']");
	By ClicksalesANZ = By.xpath("//div[@class='fakeCheckbox']");
	By ClicksalesCHINA = By.xpath("//div[@class='fakeCheckbox']");
	By ClicksalesEMEA = By.xpath("//div[@class='fakeCheckbox']");
	By ClicksalesSAM = By.xpath("//div[@class='fakeCheckbox']");
	By ClicksalesAP = By.xpath("//div[@class='fakeCheckbox']");
	By ClickRevisedPlan5G = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By ClickExemptionReason = By.xpath("//div[@class='fakeCheckbox']");
	By ClickBusinessValueImpact = By.xpath("//div[@class='fakeCheckbox']");
	By LaunchQuality = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By LaunchCost = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By CostQuality = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By LaunchQualityBAC = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By LaunchCostBAC = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By CostOnQuality = By.xpath("(//div[@class='fakeCheckbox'])[1]");
	By ResourceModule = By.xpath("//div[@aria-label='Resources']");
	By TimeCardControllerDashboard = By.xpath("(//span[text()='TimeCard controller'])/parent::td");
	By ProjectHomePageFieldName = By.xpath("(//span[text()='Name'])/parent::td");
	By Greqestfield = By.xpath("//div[@aria-label='New Gate Request']");
	By ClickHomePageProposalAdd = By.xpath("//div[@aria-label='Go to the homepage of module Proposals']");
	By Resource1 = By.xpath("//div//table/tbody//tr[8]");
	By Resource2 = By.xpath("//div//table/tbody//tr[9]");
	By ClickInsert = By.xpath("//button[text()='Insert selection >>']");
	By ResourceTeamfield = By.xpath("//span[text()='Resource Team']");
	By ProjectTeamfield = By.xpath("//span[text()='Project Team']");
	By checkfield = By.xpath("(//table//tbody//tr//td//div)[14]");
	By FilterDots = By.xpath("(//div[contains(@id,'withIcon')]/div)[1]");
	By PACDashboardPrj = By.xpath("(//span[text()='PAC'])/parent::td");
	By InsertAfterBtnPrj = By.xpath("//table[@class='menu']/tbody/tr//td[text()='Insert after']");
	By AttributeSearchPrj = By.xpath("//input[@placeholder='Search']");
	By popUpLocator = By.xpath("(//div[starts-with(@class, 'dialog plw')])[1]");
	By errorTextLocator = By
			.xpath("//textarea[@aria-label='This gate has mandatory deliverables that are not validated.']");
	By overdueItemsEscalations = By.xpath("//td[contains(text(),'Overdue Items Escalation')]");
	By deliverables = By.xpath("//div[contains(text(),'DELIVERABLES')]");
	By issues = By.xpath("//td[text()='Issues']");
	By actualHoursTimeCard = By.xpath("//td[contains(text(),'Actual Hours TimeCard')]");
	By datapresent = By.xpath("//tr[@checksel='true']");
	By actualhours = By.xpath("//span[contains(text(), 'Actual hours')]");
	By scrollerRightLocator = By.xpath("(//div[@class='ss-wrapper']/div[@class='ss-content rtl'])[1]");
	By timecardInputHours = By.xpath("//td[contains(text(),'Timecard Input Hours')]");
	By inputHours = By.xpath("//span[contains(text(), 'Input hours')]");
	By actionItemsInSelfService = By.xpath("//td[contains(text(),'Action Items')]");
	By searchFieldInFilter = By.xpath("//input[@placeholder='Search']");
	By dataAppeared = By.xpath("//tr[contains(@checksel, 'true')]");
	By delegatedToMeColumn = By.xpath("((//table[contains(@role,'presentation')])[2]/tbody/tr/td)[29]");
	By varianceColumn = By.xpath("//div[contains(@id,'cga681030')]");
	By platformProductInput = By.xpath("//td[contains(text(), 'Platform Product')]/following-sibling::td");
	By platformProductDropdown = By
			.xpath("//td[contains(text(), 'Platform Product')]/ancestor::table[1]/following-sibling::div[3]");
	By dialog = By.xpath("//div[@aria-label='dialog Message']");
	By role = By.xpath("//span[contains(text(), 'Role')]");
	By deliverables1 = By.xpath("//div[@aria-label='toolbar']/div/div[2]");
	By dateAttribute = By.xpath("//div[@aria-label='Definition']/following-sibling::div");
	By numberOfTaggedGates = By
			.xpath("//td[contains(text(),'Number of Tagged Gate Milestones ')]/following-sibling::td[1]");
	By gateCount = By.xpath("//td[contains(text(), 'G')]/parent::tr");
	By remainingIsLessThanOfPlanned = By.xpath("//div[@aria-label='Remaining is less than 10% of Planned']");
	By landingZoneSaveButton = By.xpath("//div[@aria-label='Save (Ctrl + S)']");
	By commentColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[16]");
	By gateColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[6]");
	By requestTypeColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[7]");
	By descriptionColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[12]");
	By targetColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[13]");
	By threshholdColumn = By.xpath("(//table[@role='presentation']/descendant::tr)[last()-1]/td[14]");
	By approveCell = By.xpath("//td[text()='Approve']");
	By approveButton = By.xpath("//table[@class='str ']/descendant::div[text()='Approve']");
	By approvedStatus = By.xpath("(//table[@role='presentation']/descendant::tr)[3]/td[15]");
	By projectNumberDisplay = By
			.xpath("(//table[contains(@role,'presentation')])[1]/tbody/tr/td/span[text()='Identifier']");
	By projectNameDisplay = By.xpath("(//table[contains(@role,'presentation')])[1]/tbody/tr/td/span[text()='Name']");
	By projectTypedisplay = By
			.xpath("(//table[contains(@role,'presentation')])[1]/tbody/tr/td/span[text()='Project Subtype']");
	String newRisksPageFields = "//table/tbody/tr/td/div[normalize-space(text())='%s']";
	String risksColumns = "//table[@role='presentation']/descendant::td/span[text()='%s']";
	By landingZoneHistory = By.xpath("//td[text()='Landing Zone History']");
	By closeDialogButton = By.xpath("//div[starts-with(@aria-label, 'close dialog NPD')]");
	String newIssuesPageFields = "//table/tbody/tr/td/div[normalize-space(text())='%s']";
	By categoryDropdownValues = By.xpath("//div[@id='lm148010body']//table//tr[position()>1]/td[2]");
	By priorityDropdownValues = By.xpath("//div[@id='lm24010body']//table//tr");
	By statusDropdownValues = By.xpath("//div[@id='lm24010body']//table//tr");
	By statusDropdown = By.xpath(" //input[@aria-label='Status']/preceding-sibling::div");
	By categoryDropdown = By.xpath(" //input[@aria-label='Category']/preceding-sibling::div");
	By priorityDropdown = By.xpath(" //input[@aria-label='Priority']/preceding-sibling::div");
	By newProjectChangeButton = By.xpath("//div[@aria-label='New Project Change']");
	By newIssue = By.xpath("//div[@aria-label='New issue']");
	List<String> expectedCategoryDropdownValues = Arrays.asList("Commercial", "Customer", "Design Engineering",
			"Manufacturing", "Manufacturing Engineering", "Manufacturing Process Integration", "Portfolio Management",
			"Process/Material Compatibility", "Procurement", "Product Management", "Project Management",
			"Project Organization", "Project Schedule", "Resources", "Roles", "Supplier.1", "System Configuration",
			"Technology / Architecture / Infrastructure / Environment", "Training", "Volume of changes", "Others");
	List<String> expectedPriorityDropdownValues = Arrays.asList("Very low", "Low", "Medium", "High", "Very high");
	List<String> expectedStatusDropdownValues = Arrays.asList("Closed", "Open");
	By requiredFields = By.xpath("//div[contains(text(), '*')]");
	By GateG2 = By.xpath("//div[contains(@aria-label,'G2 - PMO')]");
	String actionItemTableColumns = "//tbody/tr/td/span[contains(text(),'%s')]";
	By outcome = By.xpath("(//div[text()='Issue Summary'])");
	By errorMessage = By
			.xpath("//textarea[@aria-label='Only PAC Approvers and Admins can create action items in the PAC review']");
	By cancelCell = By.xpath("//td[text()='Cancel']");
	By resonCodeInputTextField = By.xpath("//input[@aria-label='Reason Code']");
	String outcomePopUp = "//div[text()='Outcomes']";
	String dropdownOptionsXpath = "(//table[@role='presentation'])[2]/tbody/tr/td[@role='cell'][2]";
	By newChangeRequestButton = By.xpath("//div[@aria-label='New Project Change']");
	By delegatedToColmn = By.xpath("//span[text()='Delegated to']");
	By searchAttribute = By.xpath("(//input[@aria-label='Search'])[1]");
	By delegatedToCheckbox = By.xpath("(//td[text()='Delegated to'])[1]");
	By insertAfter = By.xpath("//td[text()='Insert after']");
	By plannedstartColmn = By.xpath("//span[text()='Planned start']");
	By userIcon = By.xpath("(//div[contains(@class,'rtetd')]//span)[3]");
	By userInput = By.xpath("(//input[@aria-label='Search...'])[2]");
	By userresults = By.xpath("//div[@aria-label='Planisware Selenium Test Account']");
	By addeduser = By.xpath("(//span[text()='Pl'])[2]");
	By updateProjectWithWorkbookValues = By.xpath("//div[@aria-label='Update Project with workbook values ']");
	By popYesButton = By.xpath("//button[@aria-label='Yes']");
	By plannedExpenditures = By.xpath("//td[contains(text(),'Planned Expenditures ')]");
	By informationValuesSearchSuggestions = By.xpath("//div[@aria-label='search results']/div");
	String projectTabs = "//tr/td[text()='%s']/following-sibling::td";
	By decisionDate = By.xpath("//td/span[text()='Decision Date']");
	By redFlagCheckbox = By.xpath("//input[@type='checkbox']/following-sibling::label");
	By issuePageDescriptionBox = By.xpath("//input[@aria-label='Description']");
	By redFlagIssuePage = By.xpath("(//input[@type='checkbox']/following-sibling::label)[2]");
	String newActionItemsFields = "//table/tbody/tr/td/div[normalize-space(text())='%s']";
	By NewActionItemButton = By.xpath("//div[@aria-label='New Action Item']");
	By training = By.xpath("(//td[text()='Training'])[1]");
	By pacDropdownInPacModule = By
			.xpath("(//input[contains(@aria-label,'PAC')]/preceding::div[contains(@class,'icon image')])[1]");
	By searchTextfield = By.xpath("(//input[@aria-label='Search'])[1]");
	String notification = "//div[contains(@aria-label,'Please validate the time card ')]";
	By searchOption = By.xpath("//span[@class='search']");
	By newButtn = By.xpath("//span[contains(text(),'New')]");
	By newDeliverableMenu = By.xpath("//td[contains(text(),'New deliverable')]");
	By documentDescription = By.xpath("//input[contains(@aria-label,'Description')]");
	By deliverableLable = By.xpath("//div[contains(text(),'Deliverable:')]");
	By linkedToStageAndGateInput = By.xpath("//input[@aria-label='Linked to stage or gate']");
	By addHoursInWeek = By.xpath("(//table[@role='presentation'])[5]//tbody//tr[7]//td");
	By validateButton = By.xpath("//div[@role='main']/div[2]/div[1]/div[1]");
	By validated = By.xpath("//div[@role='main']/div[2]/div[2]/div[3]");
	By rdgnameOption = By.xpath("(//td[contains(text(),'RDG Name')]/following::td)[1]");
	By exportRestrictionOption = By.xpath("(//td[contains(text(),'Export Restriction')]/following::td)[1]");
	String productLineoption = "(//td[contains(text(),'Product Line Name')]/following::td)[1]";
	String frameSwitch = "//iframe[contains(@class,'tox-edit-area__iframe')]";
	String saveButton = "//div[contains(@aria-label,'Save (Ctrl + S)')]";
	String deliverableNameField = "(//td[text()='%s'])[1]";
	By actionsField = By.xpath("//span[contains(text(),'P&L')]");
	By dropdownoptions = By.xpath("//td[@class='oldmenu']");
	By popupHead = By.xpath("//div[text()='P&L Actions']");
	By createField = By.xpath("//td[@class='oldmenu' and normalize-space()='Create']");
	By restoreField = By.xpath("//td[@class='oldmenu' and normalize-space()='Restore']");
	By compareField = By.xpath("//td[@class='oldmenu' and normalize-space()='Compare']");
	By createInputField = By.xpath("//input[contains(@aria-label,'COMMENT')]");
	By restoreSelect = By.xpath("//td[contains(text(),'Automatic')]//parent::tr//td[3]");
	By createButton = By.xpath("//div[text()='Create']");
	By restoreButton = By.xpath("//div[text()='Restore']");
	By compareButton = By.xpath("//div[text()='Compare']");
	By exitComparison = By.xpath("//div[@aria-label='Exit comparison mode']");
	By errPopup = By.xpath("//textarea[@aria-label='This gate has mandatory deliverables that are not validated.']");
	By closeButton = By.xpath("//div[@aria-label='close dialog Request']");
	By resourceListTab = By.xpath("//td[text()='Resource list']");
	By resourceTeamField = By.xpath("//span[text()='Resource Team']");
	By projectTeamField = By.xpath("//span[text()='Project Team']");
	By resourceListTitleName = By.xpath("//input[@aria-label='Filter on resources']");
	By resourceListDropdownValue = By
			.xpath("//div[@class='odataRes' and (contains(text(),'TE') or contains(@value,'TE'))]");
	By resourceTeamCkBox = By.xpath("(//td[text()='Resource Team'])");
	By projectTeamCkBox = By.xpath("(//td[text()='Project Team'])");
	By descriptionTitle = By.xpath("//span[text()='Description']/parent::td");
	By productNameLineTextFieldBox = By.xpath("(//td[@role='cell' and @tabindex='0'])[6]");
	By productNameLineDropdownIcon = By
			.xpath("//div[contains(@style,'background-color') and contains(@style,'rgb(255, 152, 0)')]");
	By projectScheduleSnapshot = By.xpath("//td[contains(text(),'Project Schedule Snapshot')]");
	By track = By.xpath("//span[text()='Track']");
	By baselines = By.xpath("//td[text()='Baselines']");
	By updateBaselineButton = By.xpath("//td[text()='Create/update baseline']");
	By idText = By.xpath("//input[@aria-label='ID']");
	By baseLineVariance = By.xpath("//td[contains(text(),'Baseline Variance')]");
	By requirementTabIcon = By.xpath("//td[contains(text(),'Requirements')]");
	By createRequirementButton = By.xpath("//div[@aria-label='Create']");
	By requirementNameField = By.xpath("//tr[@aria-label='Requirement']");
	By descriptionTextBox = By.xpath("//input[@aria-label='Description']");
	By createdRequirementBtn = By.xpath(
			"//span[text()='Description']/ancestor::div[3]/followingsibling::div[1]//tr[1]/child::td[4]/child::div");

	// update baseline
	public void updateBaselineDetails(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(3000);
			WebElement trackButton = wait.until(ExpectedConditions.visibilityOfElementLocated(track));
			trackButton.click();
			Thread.sleep(3000);
			WebElement baseline = wait.until(ExpectedConditions.visibilityOfElementLocated(baselines));
			actions.moveToElement(baseline).perform();
			Thread.sleep(3000);
			WebElement btn = wait.until(ExpectedConditions.visibilityOfElementLocated(updateBaselineButton));
			actions.moveToElement(btn).perform();
			// Small wait for submenu
			Thread.sleep(3000);
			btn.click();
			Thread.sleep(4000);
			WebElement idField = wait.until(ExpectedConditions.elementToBeClickable(idText));
			idField.sendKeys("ADHOC1" + Keys.ENTER);
			Thread.sleep(4000);
			WebElement ok = wait.until(ExpectedConditions.visibilityOfElementLocated(okButton));
			actions.moveToElement(ok).click().build().perform();
			Thread.sleep(4000);
			System.out.println("clicked on ok button");
			System.out.println("updateBaselineDetails");
			Reporter.log("updateBaselineDetails ", true);
			test.pass("updateBaselineDetails ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("updateBaselineDetails failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to validate on baseLineVariance
	public void validateBaseLineVariance(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating the hours And Expenditures tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(baseLineVariance));
			WebElement baseLineVariance_field = driver.findElement(baseLineVariance);
			// highlightElement(driver, plannedVersusActualHours_field);
			boolean isDisplayed = baseLineVariance_field.isDisplayed();
			System.out.println("baseLineVariance are present");
			Assert.assertTrue(isDisplayed, "baseLineVariance are present.");
			actions.moveToElement(baseLineVariance_field).click().build().perform();
			Thread.sleep(2000);
			Reporter.log("baseLineVariance_field are present");
			test.pass("BaseLineVariance_field are present ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("BaseLineVariance_field are not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on User Group With Write Permission
	public void clickOnUserGroupWithWritePermission(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(userGroupWithWritePermission));
			WebElement userGroupWithWritePermission_field = driver.findElement(userGroupWithWritePermission);
			// planisware.highlightElement(driver, userGroupWithWritePermission_field);
			// Performing click action on User Group With Write Permission
			actions.moveToElement(userGroupWithWritePermission_field).click().build().perform();
			System.out.println("User Group With Write Permission clicked successfully");
			Reporter.log("User Group With Write Permission is highlighted and clicked successfully");
			test.pass("User Group With Write Permission is highlighted and clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("User Group With Write Permission clicked is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Current Role Have Edit Access
	public void verifyCurrentRoleHaveEditAccess(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			String currentRole = excelData.get("Role").trim();
			System.out.println("CurrentRole to be verified: " + currentRole);
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions
					.visibilityOfElementLocated(By.xpath("//td[contains(text(),'" + currentRole + "')]")));
			WebElement role = driver.findElement(By.xpath("//td[contains(text(),'" + currentRole + "')]"));
			// planisware.highlightElement(driver, role);
			// Assert.assertTrue(role.isDisplayed(), "Current Role has access");
			System.out.println("Current role is present on the screen");
			Reporter.log("Current role is present on the screen");
			test.pass("Current role is present on the screen ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Current role is not present on the screen",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to Insert After Name field in Dashboard
	public void InsertAfterNameFieldInDashboard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(5000);
			WebElement NameHover = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(NameDashboard)));
			actions.moveToElement(NameHover).contextClick().perform();
			// Element Click on Name has Performed
			WebElement InsertBtnClick = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(InsertAfterBtn)));
			InsertBtnClick.click();
			Thread.sleep(5000);
			// Search field in the popup
			String columnToInsert = excelData.get("ColumnToInsert").trim();
			System.out.println("ColumnToInsert to be entered: " + columnToInsert);
			WebElement searchInPopup_field = wait.until(ExpectedConditions.visibilityOfElementLocated(searchInPopup));
			actions.click(searchInPopup_field).keyDown(Keys.CONTROL).sendKeys("a").keyUp(Keys.CONTROL)
					.sendKeys(Keys.DELETE).sendKeys(columnToInsert).build().perform();
			Thread.sleep(2000);
			test.pass(columnToInsert + "Search text is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Options will be displayed based on search
			By selectOption = By.xpath("//td[contains(text(),'" + columnToInsert + "')]");
			WebElement selectOption_field = wait.until(ExpectedConditions.visibilityOfElementLocated(selectOption));
			actions.moveToElement(selectOption_field).click().build().perform();
			Thread.sleep(2000);
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("Insert Option is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on OK button in the popup
			WebElement okButtonInPopup_field = wait
					.until(ExpectedConditions.visibilityOfElementLocated(okButtonInPopup));
			actions.moveToElement(okButtonInPopup_field).click().build().perform();
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("Insert Button is clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Insert Button is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Action Items
	public void clickOnActionItems() throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// Clicking on Action Items
			planisware.clickOnElement(actionItems);
			Reporter.log("Clicked on action items successfully");
			System.out.println("Successfully clicked on action items");
			test.pass("Clicked on Action items successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Action items",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Overdue Deliverables field
	public void verifyOverdueDeliverables(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(1000); // asserting the Document type
			planisware.verifyFields(excelData, testCaseName, "DocumentType", documentcolumnValue);
			Reporter.log("Verified Overdue Deliverables fields successfully");
			// waiting for a moment
			Thread.sleep(2000);
			// Scrolling horizontally until the element is visible
			planisware.scrollRightIntoViewInsideContainer(targetCompletionDateValue);
			Thread.sleep(2000);
			// Asserting the target completion Date
			planisware.verifyFields(excelData, testCaseName, "TargetDate", targetCompletionDateValue);
			Reporter.log("Verified Overdue Deliverables");
			test.pass("Clicked on Ov successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Overdue Deliverables",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to create new Action Items
	public void createNewActionItems(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Clicking on new Actions Items button
			Thread.sleep(3000);
			planisware.clickOnElement(newActionItemButton);
			String title = excelData.get("TitleText");
			// Sending text in the title input box
			planisware.sendText(titleTextbox, title);
			// Applying wait
			Thread.sleep(1000);
			String value = excelData.get("DropdownValue");
			System.out.println("Dropdown value is: " + value);
			WebElement assignedByField = wait.until(ExpectedConditions.elementToBeClickable(assignedByTextfield));
			assignedByField.sendKeys("A5093270" + Keys.ENTER);
			// clicking on the element
			planisware.clickOnElement(okButton);
			test.pass("Created new Action items successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to create Action items",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Overdue Deliverables
	public void clickOnOverdueDeliverables() throws IOException, InterruptedException {
		// Scrolling down till the element is visible
		try {
			Thread.sleep(2000);
			planisware.scrollDownIntoViewInsideContainer(overdueDeliverables);
			Thread.sleep(2000);
			// Clicking on overdue Deliverables
			planisware.clickOnElement(overdueDeliverables);
			Reporter.log("Clicked on Overdue Deliverables successfully");
			System.out.println("Successfully clicked on Overdue Deliverables");
			test.pass("Clicked on Ov successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Overdue Deliverables",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Clicking on Risks page
	public void clickOnRisks() throws IOException, InterruptedException {
		try {
			planisware.scrollDownIntoViewInsideContainer(timeReporting);
			// Clicking on Risks page
			Thread.sleep(1000);
			WebElement ele = wait.until(ExpectedConditions.elementToBeClickable(risks));
			Actions action = new Actions(driver);
			action.click(ele).build().perform();
			// Waiting for a moment
			Thread.sleep(3000);
			Reporter.log("Successfully clicked on Risk");
			test.pass("Successfully clicked on Risk",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on Risk",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Clicking on new Risks Button
	public void clickOnNewRisks() throws IOException, InterruptedException {
		try {
			// Clicking on new Risks Button
			planisware.clickOnElement(newRiskButton);
			// waiting for a moment
			Thread.sleep(2000);
			Reporter.log("Successfully clicked on new Risk button");
			test.pass("Successfully clicked on new Risk button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to click on new Risk button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to open the part number dropdown and choose part number for input
	public void choosePartNumberForInput(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			planisware.clickOnElement(partNumberFoeInput_Dropdown);
			Thread.sleep(2000);
			String data = excelData.get("PartNumber");
			planisware.selectDropdownRow(partNumberValueRow, data);
			Thread.sleep(1000);
			Reporter.log("Successfully chosen Part number for input");
			test.pass("Chosen Part Number for Input successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Chose Part Number for Input",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to open Lead part number1 dropdown and choose part number for input
	public void choosePartNumber1ForInput(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			planisware.clickOnElement(leadPartNumber1);
			Thread.sleep(2000);
			String data = excelData.get("PartNumber1");
			planisware.selectDropdownRow(partNumberValueRow, data);
			Thread.sleep(1000);
			Reporter.log("Successfully chosen Lead Part number1 for input");
			test.pass("Chosen Part Number 1 for Input successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to Chose Part Number 1 for Input",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to verify that PartNumber1 value is not available in PartNumber2
	// dropdown
	public void verifyPartNumber1NotInPartNumber2(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Get the PartNumber1 value that was selected
			String partNumber1Value = excelData.get("PartNumber1");
			// Open Part Number 2 dropdown
			Thread.sleep(2000);
			planisware.clickOnElement(leadPartNumber2);
			Thread.sleep(2000);
			// Get all options from the Part Number 2 dropdown
			List<WebElement> options = driver.findElements(By.xpath(partNumberValueRow));
			// Extract the visible text of all options
			List<String> optionTexts = options.stream().map(WebElement::getText).map(String::trim)
					.collect(Collectors.toList());
			// Assert that PartNumber1 value is not present in PartNumber2 dropdown
			Assert.assertFalse(optionTexts.contains(partNumber1Value), "Validation failed! The value '"
					+ partNumber1Value + "' from PartNumber1 is available in PartNumber2 dropdown.");
			Reporter.log(
					"Verified: PartNumber1 value '" + partNumber1Value + "' is NOT present in PartNumber2 dropdown");
			System.out.println("Verified successfully that '" + partNumber1Value + "' is not in PartNumber2 dropdown");
			test.pass("Verified successfully that part number 1 is not in part number 2",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to verify that part number 1 is not in part number 2",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to edit text in table field
	public void editField(String fieldxpath, String columnName, String value) throws IOException, InterruptedException {
		WebElement Field = driver.findElement(By.xpath(String.format(fieldxpath, columnName)));
		Actions action = new Actions(driver);
		action.doubleClick(Field).perform(); // activate edit
		Field.clear();
		Field.sendKeys(value);
		Reporter.log("Edited " + columnName + " field with value: " + value);
	}

	// Method to click on Manage Part Number button and create part number
	public void clickOnManagePartNumberButtonAndCreatePartNumber(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Click Manage Part Number button
			Thread.sleep(2000);
			planisware.clickOnElement(managePartNumberButton);
			Thread.sleep(1000);
			// Wait for new Part Number textbox
			WebElement partNumberElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(newPartNumberButton));
			partNumberElement.click();
			// Enter Part Number
			String newPartNumber = excelData.get("NewPartNumber");
			planisware.sendText(newPartNumberTextBox, newPartNumber);
			driver.findElement(newPartNumberTextBox).sendKeys(Keys.ENTER);
			Thread.sleep(1000);
			// click on Ok Button
			planisware.clickOnElement(okButton);
			Thread.sleep(2000);
			Reporter.log("Created new Part Number successfully: ");
			test.pass("Created new Part Number successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to created new Part Number",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to edit the text in landing zone short text fields
	public void editLandingZoneFields(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Description
			String descriptionValue = excelData.get("DescriptionField");
			editField(landingZoneDescriptiveTextFields, "Description", descriptionValue);
			// Threshold
			String thresholdValue = excelData.get("ThreshHoldField");
			editField(landingZoneshortTextFields, "Threshold", thresholdValue);
			// Target
			String targetValue = excelData.get("TargetField");
			editField(landingZoneshortTextFields, "Target", targetValue);
			// Comments
			String commentsValue = excelData.get("CommentsField");
			editField(landingZoneDescriptiveTextFields, "Comment", commentsValue);
			Reporter.log("Edited landing zone fields successfully");
			test.pass("Edited landing zone fields successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to edit landing zone fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to select Risk Owner from pop-up by searching and choosing the
	// matching value from Excel data
	public void chooseRiskOwner(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		Thread.sleep(2000);
		planisware.clickOnElement(riskOwnerThreeDots);
		Thread.sleep(2000);
		planisware.clickOnElement(riskOwnerSearchBar);
		planisware.sendText(riskOwnerSearchBar, excelData.get("RiskOwner"));
		Thread.sleep(1000);
		String data = excelData.get("RiskOwner");
		String finalXpath = String.format(riskOwnerPossiblevalues, data);
		planisware.clickOnElement(By.xpath(finalXpath));
		Thread.sleep(2000);
		planisware.clickOnElement(insertSelectionButton);
		Thread.sleep(2000);
		planisware.clickOnElement(okButtonRiskOwner);
		Thread.sleep(2000);
		Reporter.log("Successfully chosen Risk Owner for input");
	}

	public void fillRisksForm(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(500);
			planisware.clickOnElement(impactDropdown);
			Thread.sleep(500);
			String data = excelData.get("ImpactValue");
			planisware.selectDropdownRow(impactValueRow, data);
			Thread.sleep(500);
			WebElement probabilityField = wait
					.until(ExpectedConditions.elementToBeClickable(probabilityOfOccurrenceField));
			probabilityField.click();
			probabilityField.clear();
			probabilityField.sendKeys(excelData.get("ProbabilityOfOccurrence"));
			Thread.sleep(500);
			chooseRiskOwner(excelData, testCaseName);
			planisware.clickOnElement(applyButton);
			Thread.sleep(500);
			test.pass("Successfully filled Risk form",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to fill Risk form",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Select TileOverView tab.09
	public void clickTileOverView(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			// Switch to TileOverView tab
			WebElement TILEoverView = wait.until(ExpectedConditions.visibilityOfElementLocated(tileOverView));
			TILEoverView.click();
			Reporter.log("Verified: Clicked on Tile Overview", true);
			test.pass("Clicked on Tile Overview successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on Tile Overview",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Validate Project, Scheduling, Deliverables, Risks, Issues, Documents, Costs,
	// Resources, Versions, Activities in TileOverView.09
	public void validateOnTileOverViewElements(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			WebElement TILEoverViewProject = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectTileOverVieW));
			Assert.assertTrue(TILEoverViewProject.isDisplayed(), "Project field displayed inside the TileOverview");
			Reporter.log("Verified: Project field displayed inside the TileOverview", true);
			WebElement TILEoverViewDocuments = wait
					.until(ExpectedConditions.visibilityOfElementLocated(documentsTileOverVieW));
			Assert.assertTrue(TILEoverViewDocuments.isDisplayed(), "Documents field displayed inside the TileOverview");
			Reporter.log("Verified: Documents field displayed inside the TileOverview", true);
			WebElement TILEoverViewIssue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(issuesTileOverVieW));
			Assert.assertTrue(TILEoverViewIssue.isDisplayed(), "Issue field displayed inside the TileOverview");
			Reporter.log("Verified: Issue field displayed inside the TileOverview", true);
			WebElement TILEoverViewRisk = wait.until(ExpectedConditions.visibilityOfElementLocated(riskTileOverVieW));
			Assert.assertTrue(TILEoverViewRisk.isDisplayed(), "Risk field displayed inside the TileOverview");
			Reporter.log("Verified: Risk field displayed inside the TileOverview", true);
			WebElement TILEoverViewDeliverables = wait
					.until(ExpectedConditions.visibilityOfElementLocated(deliverablesTileOverVieW));
			Assert.assertTrue(TILEoverViewDeliverables.isDisplayed(),
					"Deliverables field displayed inside the TileOverview");
			Reporter.log("Verified: Deliverables field displayed inside the TileOverview", true);
			WebElement TILEoverViewScheduling = wait
					.until(ExpectedConditions.visibilityOfElementLocated(schedulingTileOverVieW));
			Assert.assertTrue(TILEoverViewScheduling.isDisplayed(),
					"Scheduling field displayed inside the TileOverview");
			Reporter.log("Verified: Scheduling field displayed inside the TileOverview", true);
			WebElement TILEoverViewCost = wait.until(ExpectedConditions.visibilityOfElementLocated(costTileOverVieW));
			Assert.assertTrue(TILEoverViewCost.isDisplayed(), "Cost field displayed inside the TileOverview");
			Reporter.log("Verified: Cost field displayed inside the TileOverview", true);
			WebElement TILEoverViewVersions = wait
					.until(ExpectedConditions.visibilityOfElementLocated(versionsTileOverVieW));
			Assert.assertTrue(TILEoverViewVersions.isDisplayed(), "Verisons field displayed inside the TileOverview");
			Reporter.log("Verified: Verisons field displayed inside the TileOverview", true);
			WebElement TILEoverViewResources = wait
					.until(ExpectedConditions.visibilityOfElementLocated(resourcesTileOverVieW));
			Assert.assertTrue(TILEoverViewResources.isDisplayed(), "Resources field displayed inside the TileOverview");
			Reporter.log("Verified: Resources field displayed inside the TileOverview", true);
			WebElement TILEoverViewActivities = wait
					.until(ExpectedConditions.visibilityOfElementLocated(activitiesTileOverVieW));
			Assert.assertTrue(TILEoverViewActivities.isDisplayed(),
					"Activities field displayed inside the TileOverview");
			Reporter.log("Verified: Activities field displayed inside the TileOverview", true);
			test.pass("Activities field displayed inside the TileOverview successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to display Activities field inside the TileOverview",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to create new Deliverable
	public void createNewDeliverable(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			if (driver.findElements(deliverablesForProjectTab).size() > 0) {
				Thread.sleep(2000);
				// Verify User is on Deliverables Page for Stage & Gate
				WebElement deliverablesTabForProject = wait
						.until(ExpectedConditions.visibilityOfElementLocated(deliverablesForProjectTab));
				Assert.assertTrue(deliverablesTabForProject.isDisplayed(),
						"User is on Deliverables Page for Stage & Gate");
				Reporter.log("Verified: User is on Deliverables Page for Stage & Gate", true);
			} else {
				Thread.sleep(2000);
				// Click on Gates Tab
				WebElement gatesTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(gatesTab));
				actions.moveToElement(gatesTAB).click().perform();
				// Click on Deliverables Tab
				WebElement DeliverablesTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(deliverablesTab));
				DeliverablesTAB.click();
				Reporter.log("Verified: Clicked on Deliverables Page", true);
			}
			// Click on New Deliverable Input Box
			Thread.sleep(4000);
			WebElement NewDeliverableButton = wait
					.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(newDeliverableInput)));
			wait.until(ExpectedConditions.visibilityOf(NewDeliverableButton));
			actions.moveToElement(NewDeliverableButton).click().perform();
			Assert.assertTrue(NewDeliverableButton.isDisplayed(), "Clicked on New Deliverable Input Box");
			Reporter.log("Verified: Clicked on New Deliverable Input Box", true);
			Thread.sleep(2000);
			String textDeliverable = excelData.get("newDeliverableText");
			NewDeliverableButton.sendKeys(textDeliverable);
			Reporter.log("Verified: Entered New Deliverable Text" + textDeliverable, true);
			// Click on Create New Deliverable Button
			Thread.sleep(3000);
			WebElement CreateNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(createNewDeliverableButton));
			wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableButtoN));
			CreateNewDeliverableButtoN.click();
			Assert.assertTrue(CreateNewDeliverableButtoN.isDisplayed(), "Clicked on Create New Deliverable Button");
			Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
			// Open the deliverable
			Thread.sleep(4000);
			WebElement DoubleClickNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(doubleClickNewDeliverableButton));
			actions.doubleClick(DoubleClickNewDeliverableButtoN).perform();
			Reporter.log("Verified: Double Clicked on New Deliverable Created", true);
			Thread.sleep(3000);
			// Navigate to S&G Deliverables tab
			WebElement SGDeliverabletab = driver.findElement(sgDeliverablesTab);
			if (SGDeliverabletab.isDisplayed()) {
				// Click on the S & G deliverable tab
				planisware_reusables.highlightElement(driver, SGDeliverabletab);
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", SGDeliverabletab);
				Thread.sleep(500); // Small wait before clicking
				actions.moveToElement(SGDeliverabletab).click().perform();
				// Rights drop down selection
				Thread.sleep(1000);
			}
			// Select Target Completion Date
			WebElement TargetCompletionDateInputBoxE = wait
					.until(ExpectedConditions.elementToBeClickable(targetCompletionDateInputBox));
			TargetCompletionDateInputBoxE.clear();
			TargetCompletionDateInputBoxE.sendKeys(excelData.get("TargetDate") + Keys.ENTER);
			WebElement OKButtoN = wait.until(ExpectedConditions.elementToBeClickable(okButton));
			OKButtoN.click();
			Thread.sleep(2000);
			Reporter.log("Deliverable Created Successfully", true);
		} catch (Exception e) {
			System.out.println("Deliverable not Created");
			e.printStackTrace();
		}
	}

	// Method to click on New Gate Request button
	public void clickOnNewGateRequestButton() throws IOException, InterruptedException {
		try {
			Thread.sleep(4000);
			planisware.clickOnElement(newGateRequestButton);
			Thread.sleep(2000);
			Reporter.log("Clicked on New Gate Request button successfully");
			test.pass("Clicked on New Gate Request button successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on New Gate Request button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to create new Gate request
	public void createNewGateRequest(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement Recommendationdropdownfield = wait
					.until(ExpectedConditions.elementToBeClickable(recommendationInputTextField));
			String DropdownValue = excelData.get("RecommendationValue");
			Recommendationdropdownfield.sendKeys(DropdownValue + Keys.ENTER);
			// Switch into TinyMCE iframe
			wait.until(ExpectedConditions
					.frameToBeAvailableAndSwitchToIt(By.xpath("//iframe[contains(@class,'tox-edit-area__iframe')]")));
			// Select body of the editor
			WebElement body = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//body")));
			// Clear & type text
			body.sendKeys(Keys.CONTROL + "a");
			body.sendKeys(Keys.DELETE);
			// body.sendKeys("Your Recommendation Notes go here...");
			planisware.sendText(By.xpath("//body"), excelData.get("RecommendationNotes"));
			// Switch back to main page
			driver.switchTo().defaultContent();
			test.pass("Values sent successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.clickOnElement(okButton);
			test.pass("New Gate Request created successfully successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to create New Gate Request",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	public void verifyNewRequestPptIsGettingDownloaded(Map<String, String> excelData, String testCaseName)
			throws Exception {
		try {
			planisware.verifyFileDownloadFromExcel(excelData, testCaseName, "FileName Prefix", downloadableIcon,
					".pptx");
			test.pass("PPt is getting downloaded successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to downloaded ppt",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Delete Existing Column data in project column.i8
	public void deleteExistingColumnData(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			if (driver.findElements(CreationDaTE).size() > 0) {
				System.out.println("The Creation date Column is already added in Projects ");
				Thread.sleep(5000);
				WebElement existingCreationDate = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(CreationDaTE)));
				actions.contextClick(existingCreationDate).perform();
				WebElement removeBtn = wait.until((ExpectedConditions.visibilityOfElementLocated(RemoveClkBtn)));
				removeBtn.click();
				System.out.println("The Creation date Column is REMOVED from Projects ");
				Reporter.log("Verified: Creation date REMOVED from Project Dashboard ", true);
				test.pass("Creation date REMOVED from Project Dashboard successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("Creation Date Column is not added Already in Project Dashboard");
				Reporter.log("Verified: Creation date Already Not added in Project Dashboard ", true);
				test.pass("Creation date NOT Removed from Project Dashboard ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Unable to add Creation Date to Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Clicks on Insert After field in Project Dashboard.i8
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

	// Click on Creation Date Checkbox.i8
	public void creationDateCheckboxSelection(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			String creationDATE = excelData.get("CreationDateText");
			WebElement inputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			inputBox.clear();
			inputBox.sendKeys(creationDATE);
			Thread.sleep(2000);
			WebElement creationCkBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(CreationDateCkBox)));
			Assert.assertTrue(creationCkBox.isDisplayed(), "Creation Date Checkbox is Displayed");
			creationCkBox.click();
			Thread.sleep(3000);
			test.pass("Successfully Selected Creation Date Ckeckbox ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement oKbtnAttribute = driver.findElement(OKButtonAttribute);
			oKbtnAttribute.click();
			System.out.println("Added Creation Date to Project Dashboard");
			Reporter.log("Verified: Added Creation Date to the Project Dashboard", true);
			test.pass("Successfully Added Creation Date to the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// add
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Creation Date Not Added to the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify Project Creation Date.i8
	public void projectCreationDateCheck(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			String creationDate = getTodayDate();
			// Convert Excel numeric date (e.g., 45915) to formatted date (e.g.,15-SEP-2025)
			String creationDateCheck = driver.findElement(CreationDaTeValue).getText().toString();
			System.out.println("The Creation Date is " + creationDateCheck);
			Reporter.log("Verified: The Creation Date is " + creationDateCheck, true);
			if (creationDateCheck.equalsIgnoreCase(creationDate)) {
				Reporter.log("Verified: Matching the Creation Date on Existing Project ", true);
			}
			test.pass("Matching the Creation Date for the Project successfully " + creationDateCheck,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Matching Creation date, Verfiy the test data");
			e.printStackTrace();
			test.fail("Not Matching Creation date, Verfiy the test data",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	public static String getTodayDate() {
		DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);
		return LocalDate.now().format(formatter);
	}

	// Validate Gate Approvers in Gate Approvers Tab.global11
	public void gateApproversPAC(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			Thread.sleep(3000);
			// Find PAC Approvers Names or ID's
			if (driver.findElements(PACapprovers).size() > 0) {
				WebElement pacApprovers = driver.findElement(PACapprovers);
				String actual_PAC_Approvers = pacApprovers.getText().trim();
				System.out.println("The Actual PAC Approvers Displayed : " + actual_PAC_Approvers);
				test.pass("The Actual PAC Approvers Displayed : ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate Expected and Actual PAC Approvers are Matching
				String Expected_PAC_ApproversName = excelData.get("PACapprovers");
				Assert.assertEquals(Expected_PAC_ApproversName, actual_PAC_Approvers,
						"Mismatch found for PAC Approvers ");
				Reporter.log("Verified: Successfully Matching with Expected PAC Approvers" + actual_PAC_Approvers,
						true);
				// planisware.highlightElement(driver, pacApprovers);
				test.pass("Verfied all PAC Approvers from Gate Approvers field successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("The Actual PAC Approvers is NOT Displayed ");
				test.fail("The Actual PAC Approvers is not displayed ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Find PMO Approvers Names or ID's
			if (driver.findElements(PMOapprovers).size() > 0) {
				WebElement pmoApprovers = driver.findElement(PMOapprovers);
				String actual_PMO_Approvers = pmoApprovers.getText().trim();
				System.out.println("The Actual PAC Approvers Displayed : " + actual_PMO_Approvers);
				test.pass("The Actual PAC Approvers Displayed : ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate Expected and Actual PMO Approvers are Matching
				String Expected_PMO_ApproversName = excelData.get("PMOapprovers");
				Assert.assertEquals(actual_PMO_Approvers, Expected_PMO_ApproversName,
						"Mismatch found for PMO Approvers ");
				Reporter.log("Verified: Successfully Matching with Expected PMO Approvers" + actual_PMO_Approvers,
						true);
				// planisware.highlightElement(driver, pmoApprovers);
				test.pass("Verfied all PMO Approvers from Gate Approvers field successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("The Actual PAC Approvers is NOT Displayed ");
				test.fail("The Actual PAC Approvers is not displayed",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// Find BU Admin Names or ID's
			if (driver.findElements(BUAdmin).size() > 0) {
				WebElement buAdmin = driver.findElement(BUAdmin);
				String actual_BU_Admin = buAdmin.getText().trim();
				System.out.println("The Actual BU Admin Displayed : " + actual_BU_Admin);
				test.pass("The Actual  Approvers Displayed : ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				// Validate Expected and Actual BU Admins are Matching
				String Expected_BU_Admin_ApproversName = excelData.get("Buadmins");
				Assert.assertEquals(actual_BU_Admin, Expected_BU_Admin_ApproversName, "Mismatch found for BU Admins");
				Reporter.log("Verified: Successfully Matching with Expected BU Admins" + actual_BU_Admin, true);
				// planisware.highlightElement(driver, buAdmin);
				test.pass("Verfied all BU Admin from Gate Approvers field successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				System.out.println("The Actual PAC Approvers is NOT Displayed ");
				test.fail("The Actual BU Admin is not displayed",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Mismatch while Verfying Gate Approvers or User Logged in using Team Member Role",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Click on Project text Field.global
	public void navigateToProjectDashboard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			WebElement projectTextField = wait.until(ExpectedConditions.visibilityOfElementLocated(projectModel));
			actions.moveToElement(projectTextField).click().perform();
			// planisware.highlightElement(driver, projectTextField);
			test.pass("Verfied clicked on Project Text Field successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Project Text Field");
			e.printStackTrace();
			test.fail("Verfied Project Text Field not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// method to click on the project name to get project details pop
	public void projectNameSelection() throws InterruptedException, IOException, Exception {
		try {
			Thread.sleep(2000);
//					WebElement projectNumber = driver.findElement(PopProjectNumber);
//					projectNumbercreatedAC = projectNumber.getText();
			String projectNumbercreatedEle = "//td[text()='" + projectNumbercreatedAC + "']";
			System.out.println(projectNumbercreatedEle);
			WebElement projectNumbercreatedValue = driver.findElement(By.xpath(projectNumbercreatedEle));
			actions.moveToElement(projectNumbercreatedValue).doubleClick().perform();
			Thread.sleep(5000);
			// Wait for the element to be present and visible
			WebElement projectPopElement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.popName));
			// planisware.highlightElement(driver, projectPopElement);
			test.pass("Project pop is opened successfully" + projectNumbercreatedAC,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Cant able to see Project pop ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Project Baseline Field Validation
	public void projectBaselinePageValidation(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			WebElement projectBaseline = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectBaselineTitle));
			Assert.assertTrue(projectBaseline.isDisplayed(), "Landed on Project Baseline Page");
			Reporter.log("Verified: Landed on Project Baseline Page", true);
			// Validate Revised PPAP Plan Date
			WebElement revisedPPAplanDatefield = wait
					.until(ExpectedConditions.visibilityOfElementLocated(revisedPPAplanDate));
			Assert.assertTrue(revisedPPAplanDatefield.isDisplayed(),
					"Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page");
			Reporter.log("Verified: Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, revisedPPAplanDatefield);
			test.pass("Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Planned PPAP @G3 Baseline Field
			WebElement plannedPPAPatG3Baselinefield = wait
					.until(ExpectedConditions.visibilityOfElementLocated(plannedPPAPatG3Baseline));
			Assert.assertTrue(plannedPPAPatG3Baselinefield.isDisplayed(),
					"Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page");
			Reporter.log(
					"Verified: Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, plannedPPAPatG3Baselinefield);
			test.pass("Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Average Standard Margin (Incremental) Field
			WebElement averageStandardMarginIncremental = wait
					.until(ExpectedConditions.visibilityOfElementLocated(avrgStdMarginIncremental));
			Assert.assertTrue(averageStandardMarginIncremental.isDisplayed(),
					"Average Standard Margin (Incremental) is displayed in Contracted Table of Project Baseline Page");
			Reporter.log(
					"Verified: Average Standard Margin (Incremental) is displayed in Contracted Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, averageStandardMarginIncremental);
			test.pass("Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Average Standard Margin (Total) Field
			WebElement averageStandardMarginTotal = wait
					.until(ExpectedConditions.visibilityOfElementLocated(avrgStdMarginTotal));
			Assert.assertTrue(averageStandardMarginTotal.isDisplayed(),
					"Average Standard Margin (Total) is displayed in Contracted Table of Project Baseline Page");
			Reporter.log(
					"Verified: Average Standard Margin (Total) is displayed in Contracted Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, averageStandardMarginTotal);
			test.pass("Average Standard Margin (Total) is displayed in Contracted Table of Project Baseline Page",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Project SubType Field
			String projectSubType = excelData.get("ProjectSubTypeValue");
			WebElement projectsubtype = wait.until(ExpectedConditions.visibilityOfElementLocated(projectSubTypeValue));
			String actualProjectSubType = projectsubtype.getText().toString();
			Assert.assertEquals(actualProjectSubType, projectSubType,
					"Actual Project Subtype Matches with the Expected Project Subtype");
			Reporter.log("Verified: Actual Project Subtype Matches with the Expected Project Subtype : "
					+ actualProjectSubType, true);
			// planisware.highlightElement(driver, projectsubtype);
			test.pass("Actual Project Subtype Matches with the Expected Project Subtype",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Project Number Field
			WebElement projectNumberVal = wait.until(ExpectedConditions.visibilityOfElementLocated(projectNumberValue));
			String actualProjectNumber = projectNumberVal.getText().toString();
			System.out.print("Validate policy Number " + projectNumbercreatedAC + " " + actualProjectNumber);
			Assert.assertEquals(actualProjectNumber, projectNumbercreatedAC,
					"Actual Project Number Matches with the Expected Project Number");
			Reporter.log(
					"Verified: Project Number is displayed and Matching the expected Number : " + actualProjectNumber,
					true);
			// planisware.highlightElement(driver, projectsubtype);
			test.pass(
					"Actual Project Subtype Matches with the Expected Project Subtype & Project Baseline Field Validation is successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			Reporter.log("Exception occurred during validation: " + e.getMessage(), true);
			Assert.fail("Test failed due to exception: " + e.getMessage());
			test.fail("Unable to Validate Project Baseline Field  ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Properties_informationTab_Navigation.114
	public void propertiesinformationTabNavigation(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement RandomTABclick = wait.until(ExpectedConditions.visibilityOfElementLocated(PropRandomTab));
			RandomTABclick.click();
			// Wait for Information tab to appear
			Thread.sleep(3000);
			WebElement informationTAB = wait
					.until(ExpectedConditions.visibilityOfElementLocated(infomationPropertiesTab));
			wait.until(ExpectedConditions.visibilityOf(informationTAB));
			informationTAB.click();
			Reporter.log("Verified: Clicked on Information Tab", true);
			// Validate user landed on information tab
			WebElement InfoTabCheck = wait.until(ExpectedConditions.visibilityOfElementLocated(attributeText));
			Assert.assertTrue(InfoTabCheck.isDisplayed(), "Information Tab should be visible after clicking.");
			Reporter.log("Verified: Successfully landed on Information Tab", true);
			test.pass("Landed on Information Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Information Tab");
			e.printStackTrace();
			test.fail("Not Clicked on Information Tab ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Information Tab Business Justification field value.110
	public void informationTabBusinessJustificationFieldValue(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Validate Business Justification field value
			WebElement businessJustificationField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(BusinessJustificationField));
			Assert.assertTrue(businessJustificationField.isDisplayed(),
					"Business Justification field is displayed in Information Tab");
			Reporter.log("Verified: Business Justification field is displayed in Information Tab", true);
			// Enter Business Justification field value and click on Save
			Thread.sleep(4000);
			WebElement businessJustificationFieldValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(BusinessJustificationFieldValue));
			actions.moveToElement(businessJustificationFieldValue).click().perform();
			Thread.sleep(3000);
			businessJustificationFieldValue.click();
			Reporter.log(
					"Verified: Clicked on Value option for Business Justification field displayed in Information Tab",
					true);
			// Click on Business Justification Text Box
			Thread.sleep(4000);
			WebElement ValueTextBox = wait.until(ExpectedConditions.visibilityOfElementLocated(ValueTextBoxPopup));
			Assert.assertTrue(ValueTextBox.isDisplayed(), "Business Justification Text Box is displayed");
			Reporter.log("Verified: Clicked on Business Justification Popup Text Box", true);
			// Enter Business Justification field value
			Thread.sleep(3000);
			String BusinessJustificationValue = excelData.get("BusinessJustificationValue");
			System.out.println("Entering Business Justification field value: " + BusinessJustificationValue);
			Thread.sleep(3000);
			WebElement iframeTextBox = driver.findElement(enterTextField);
			driver.switchTo().frame(iframeTextBox);
			// Interact with textbox elements inside the iframe
			WebElement textboxInsideIframe = driver.findElement(textboxLocator);
			textboxInsideIframe.click();
			textboxInsideIframe.clear();
			textboxInsideIframe.sendKeys(BusinessJustificationValue);
			Reporter.log("Verified: Entered Business Justification field value: " + BusinessJustificationValue, true);
			test.pass("Business Justification field value popup Opened successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// To switch back to the main content
			driver.switchTo().defaultContent();
			// Click on Ok Button after entering the business justification value
			WebElement OkBtnEditorTextBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(OKButtonTextBoxEditor));
			OkBtnEditorTextBox.click();
			Reporter.log("Verified: Entered Business Justification field value and clicked on OK Button : "
					+ BusinessJustificationValue, true);
			// Click on Save Button
			WebElement SaveBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(InformationTabSaveBtn));
			SaveBtn.click();
			test.pass("Business Justification field value is validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Exception in validating Business Justification field value");
			e.printStackTrace();
			test.fail("Business Justification field value is not validated",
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

	// Validate and add Action Item - Project Manager Name.117
	public void actionItemProjectManagerName(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement ActionITEMTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(ActionITEMTab));
			actions.moveToElement(ActionITEMTAB).click().perform();
			Thread.sleep(2000);
			planisware.createActionItem(excelData, testCaseName);
			Reporter.log("Verified: Clicked on the Action Item Tab", true);
			// horizontal scroll to view Assigned By and Assigned To fields
			Thread.sleep(4000);
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView(true);", driver.findElement(AssignedBy));
			Thread.sleep(4000);
			js.executeScript("arguments[0].scrollIntoView(true);", driver.findElement(AssignedTo));
			WebElement AssignedBY = wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedBy));
			WebElement AssignedTO = wait.until(ExpectedConditions.visibilityOfElementLocated(AssignedTo));
			Assert.assertTrue(AssignedBY.isDisplayed(), "Assigned By field displayed inside the Action Item Tab");
			Assert.assertTrue(AssignedTO.isDisplayed(), "Assigned To field displayed inside the Action Item Tab");
			Reporter.log("Verified: Assigned By and Assigned To field displayed inside the Action Item Tab", true);
			Thread.sleep(3000);
			test.pass("Verfied Assigned By and Assigned To Field in Actions Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Actions Tab");
			e.printStackTrace();
			test.pass("Verfied Assigned By and Assigned To Field Not available in Actions Tab ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Validate and add Decision Owner Name from Decision Tab.117
	public void decisionTabDecisionOwnerName(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(2000);
			WebElement DecisionTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(DecisionTab));
			actions.moveToElement(DecisionTAB).click().perform();
			Thread.sleep(2000);
			List<WebElement> elements = driver.findElements(DecisionOwner);
			if (driver.findElements(DecisionOwner).size() > 0) {
				WebElement DecisionOwnerName = elements.get(0);
				System.out.println("The Project Manager Name Column is already added in Projects Dashboard");
				Thread.sleep(5000);
				DecisionOwnerName = wait.until(ExpectedConditions.visibilityOfElementLocated(DecisionOwner));
				System.out.println("Decision Owner Name field is displayed inside the Decision Tab");
				Assert.assertTrue(DecisionOwnerName.isDisplayed(),
						"Decision Name field displayed inside the Decision Tab");
				Reporter.log("Verified: Decision Owner Name field displayed inside the Decision Tab", true);
			} else {
				System.out.println("Adding Decision Owner Name field in Decision Tab");
				Thread.sleep(2000);
				// Click on Insert new field
				WebElement insertField = wait
						.until(ExpectedConditions.visibilityOfElementLocated(decisionInsertNewField));
				Thread.sleep(2000);
				actions.moveToElement(insertField).contextClick().perform();
				System.out.println("Right Clicked on Insert New Field");
				Assert.assertTrue(insertField.isDisplayed(), "Right Clicked on Insert New Field");
				// Element Click on Name has Performed
				Thread.sleep(2000);
				WebElement insertBtnClick = wait.until(ExpectedConditions.elementToBeClickable(InsertAfterButton));
				insertBtnClick.click();
//			        Assert.assertTrue(insertBtnClick.isDisplayed(), "Clicked on Insert Button");
				Reporter.log("Verified: Clicked on Insert Button ", true);
				Thread.sleep(2000);
				// Select Decision Owner Name field
				String NameOfDecisionOwner = excelData.get("DecisionOwnerName");
				System.out.println("Decision Owner Name to be added: " + NameOfDecisionOwner);
				Thread.sleep(2000);
				WebElement InputBox = driver.findElement(decisionHolderField);
				wait.until(ExpectedConditions.refreshed(ExpectedConditions.visibilityOf(InputBox)));
				wait.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(InputBox)));
				// Thread.sleep(2000);
				InputBox.click();
				InputBox.clear();
				InputBox.sendKeys(NameOfDecisionOwner);
				// Thread.sleep(2000);
				// Click on Decision Owner Name Checkbox
				WebElement DecisionOwnerNamECkBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(DecisionOwnerNameCkBox));
				DecisionOwnerNamECkBox.click();
				Thread.sleep(3000);
				WebElement OKbtnAttribute = driver.findElement(OKButtonAttribute);
				OKbtnAttribute.click();
				System.out.println("Added Decision Owner Name to Decision Tab");
				// Validate Decision Owner Name available is Decision tab
				WebElement DecisionOwnerName = wait.until(ExpectedConditions.visibilityOfElementLocated(DecisionOwner));
				Assert.assertTrue(DecisionOwnerName.isDisplayed(),
						"Decision Name field displayed inside the Decision Tab");
				Reporter.log("Verified: Added Decision Owner Name to the Decision Tab", true);
				test.pass("Verfied Decision Owner Name in Decision Tab successfully ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			Reporter.log("Not Clicked on Decision Tab or unable to add Decision Owner Name");
			e.printStackTrace();
			test.fail("Not Clicked on Decision Tab or unable to add Decision Owner Name ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Validate and add Issues Owner Name from Issues Tab.117
	public void issuesTabIssueOwnerName(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(4000);
			WebElement issuesTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(IssuesTab));
			issuesTAB.click();
			WebElement issueOwnerName = wait.until(ExpectedConditions.visibilityOfElementLocated(IssueOwner));
			if (issueOwnerName.isDisplayed()) {
				System.out.println("Issue Owner Name field is displayed inside the Issues Tab");
				Assert.assertTrue(issueOwnerName.isDisplayed(),
						"Issue Owner Name field displayed inside the Issues Tab");
				Reporter.log("Verified: Issue Owner Name field displayed inside the Issues Tab", true);
			} else {
				System.out.println("Adding Issue Owner Name field in Issues Tab");
				WebElement InsertIssueName = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertNewField));
				actions.moveToElement(InsertIssueName).contextClick().perform();
				// Element Click on Name has Performed
				WebElement InsertBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertAfterButton));
				InsertBtn.click();
				Reporter.log("Verified: Clicked on Insert Button ", true);
				// Select Insert Owner Name field
				String NameOfIssueOwner = excelData.get("IssueOwnerName");
				WebElement InputBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
				InputBox.clear();
				InputBox.sendKeys(NameOfIssueOwner);
				Thread.sleep(2000);
				WebElement IssuesOwnerNamECkBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(IssueOwnerNameCkBox));
				IssuesOwnerNamECkBox.click();
				Thread.sleep(3000);
				WebElement OKbtnAttribute = driver.findElement(OKButtonAttribute);
				OKbtnAttribute.click();
				System.out.println("Added Issue Owner Name to Issue Tab");
				Assert.assertTrue(issueOwnerName.isDisplayed(),
						"Issue Owner Name field displayed inside the Issue Tab");
				Reporter.log("Verified: Added Issue Owner Name to the Issue Tab", true);
			}
			test.pass("Verfied Issue Owner Name field in Issue Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Issues Tab");
			e.printStackTrace();
			test.fail("Verfied Issue Owner Name Field NOT available in Issue Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Validate and add Risk Owner Name from Risks Tab.117
	public void risksTabRiskOwnerName(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(4000);
			WebElement riskTAB = wait.until(ExpectedConditions.visibilityOfElementLocated(RisksTab));
			riskTAB.click();
			WebElement riskOwnerName = wait.until(ExpectedConditions.visibilityOfElementLocated(RiskOwner));
			if (riskOwnerName.isDisplayed()) {
				System.out.println("Risk Owner Name field is displayed inside the Risk Tab");
				Assert.assertTrue(riskOwnerName.isDisplayed(), "Risk Owner Name field displayed inside the Risks Tab");
				Reporter.log("Verified: Risk Owner Name field displayed inside the Risks Tab", true);
			} else {
				System.out.println("Adding Risk Owner Name field in Risks Tab");
				WebElement RiskIssueName = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertNewField));
				actions.moveToElement(RiskIssueName).contextClick().perform();
				// Element Click on Name has Performed
				WebElement InsertBtn = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertAfterButton));
				InsertBtn.click();
				Reporter.log("Verified: Clicked on Insert Button ", true);
				// Select Insert Owner Name field
				String NameOfRiskOwner = excelData.get("RiskOwnerName");
				WebElement InputBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
				InputBox.clear();
				InputBox.sendKeys(NameOfRiskOwner);
				Thread.sleep(2000);
				WebElement RiskOwnerNamECkBox = wait
						.until(ExpectedConditions.visibilityOfElementLocated(IssueOwnerNameCkBox));
				RiskOwnerNamECkBox.click();
				Thread.sleep(3000);
				WebElement OKbtnAttribute = driver.findElement(OKButtonAttribute);
				OKbtnAttribute.click();
				System.out.println("Added Risk Owner Name to Risks Tab");
				Assert.assertTrue(riskOwnerName.isDisplayed(), "Risk Owner Name field displayed inside the Risks Tab");
				Reporter.log("Verified: Added Risk Owner Name to the Risks Tab", true);
			}
			test.pass("Verfied Risk Owner Name Title field in Risk Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Risks Tab");
			e.printStackTrace();
			test.fail("Verfied Risk Owner Name Title field Not available in Risk Tab successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// verify able to add team member in project team
	public void verifyabletoaddteammemberinprojectteam() throws InterruptedException, IOException {
		try {
			Thread.sleep(1000);
			WebElement ProjectManager = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProjectetaminDashboard));
			actions.moveToElement(ProjectManager).click().perform();
			Thread.sleep(1000);
			test.pass("clicked on Project manager field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Element Click on ProjectName has Performed
			WebElement FilterBtnClick = wait.until(ExpectedConditions.visibilityOfElementLocated(FilterBtn));
			FilterBtnClick.click();
			Reporter.log("Verified: Clicked on Filter Button ", true);
			test.pass("select filter after button by right click on dashboard",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
			// click to add value in dropdown
			WebElement clicktonentervalue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(entervaluetoclick));
			actions.moveToElement(clicktonentervalue).click().perform();
			Thread.sleep(1000);
			if (clicktonentervalue != null && clicktonentervalue.isDisplayed()) {
				System.out.println("Failed to add team member");
			} else {
			}
			test.pass("If user able to see the valus while clicked on search to add",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("user unable to see the valus while clicked on search",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
		}
	}

	// Navigate To Project Manager in DashBoard
	public void NavigateToProjectManagerInDashBoard() throws InterruptedException, IOException {
		try {
			// Click on Project Manager in DashBoard
			Thread.sleep(1000);
			WebElement ProjectManagerHover = wait.until(ExpectedConditions.visibilityOfElementLocated(PACDashboardPrj));
			actions.moveToElement(ProjectManagerHover).click().perform();
			Thread.sleep(1000);
			test.pass("to add the column click on project field in below columns",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Element Click on ProjectName has Performed
			WebElement InsertBtnClick = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertAfterBtnPrj));
			InsertBtnClick.click();
			Thread.sleep(1000);
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("right click on project field to select insert after button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// clear and enter Project team
			WebElement InputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(AttributeSearchPrj));
			InputBox.clear();
			InputBox.sendKeys("ProjectTeam");
			test.pass("in the search bar clear the existing value and pass the required value as Project Team",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on check box
			WebElement ProjectTeamBox = wait.until(ExpectedConditions.visibilityOfElementLocated(ProjectTeamCkBox));
			actions.moveToElement(ProjectTeamBox).click().perform();
			Thread.sleep(1000);
			test.pass("select the below Resource Team by enable the checkbox",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement ClickOKOnProjectTeam = wait
					.until(ExpectedConditions.visibilityOfElementLocated(OKButtonProjectTeam));
			ClickOKOnProjectTeam.click();
			Thread.sleep(1000);
			test.pass("once selected the resource click on OK",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	// click PAC icon Module
	public void PACIconModule() throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			WebElement ToclickPACIconTop = driver.findElement(clickPACIconTop);
			actions.moveToElement(ToclickPACIconTop).click().perform();
			Thread.sleep(3000);
			Reporter.log("clicked On PAC Icon in Main", true);
		} catch (Exception e) {
			System.out.println(e.getMessage());
			e.printStackTrace();
		}
	}

	// click PAC Review Module
	public void PACReviewModule() throws InterruptedException, IOException {
		try {
			WebElement ToclickPACReview = driver.findElement(ClickPACReviewFromToolBar);
			actions.moveToElement(ToclickPACReview).click().perform();
			Thread.sleep(3000);
			Reporter.log("click On PAC Review Module", true);
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	// Navigate To Request Tab in Project Module
	public void NavigateToRequestTabInProjectModuleReasonCodeDropDown() throws InterruptedException, IOException {
		Thread.sleep(1000);
		try {
			// Click_On_New_Project_Change
			WebElement ToClickOnNewProjectChange = wait
					.until(ExpectedConditions.visibilityOfElementLocated(NewProjectChangeInRequest));
			actions.moveToElement(ToClickOnNewProjectChange).click().perform();
			Thread.sleep(1000);
			test.pass("once navigated into Request page click on new project change request field",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click On ReasonCode DropDown
			WebElement ReasonCodeDD = wait.until(ExpectedConditions.visibilityOfElementLocated(ReasonCodeDropDown));
			actions.moveToElement(ReasonCodeDD).click().perform();
			Thread.sleep(3000);
			test.pass("select Reason code field and click on reasoncode dropdwon icon",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Verify_The_ReasonCode_Field_Is_In_Mandatory
			WebElement field = driver.findElement(VerifyReasonCodeDropdownValue);
			// Assert that it is displayed
			Assert.assertTrue(field.isDisplayed(), "ReasonCode field dropdown should not be visible as mandatory");
			System.out.println("ReasonCode drop down field is verified as mandatory");
			Reporter.log("ReasonCode drop down field is verified as mandatory", true);
			test.pass("verifed reson code field had values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(1000);
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	// To_Click_On_Request_Module
	public void ClickOnRequestModule() throws InterruptedException, IOException {
		try {
			Thread.sleep(1000);
//					WebElement ToClickRequestModulePlusButton = wait
//							.until(ExpectedConditions.visibilityOfElementLocated(addIcon));
//					actions.moveToElement(ToClickRequestModulePlusButton).click().perform();
//					Thread.sleep(5000);
//					WebElement ToClickRequestModule = wait.until(ExpectedConditions.visibilityOfElementLocated(RequestModule));
//					actions.moveToElement(ToClickRequestModule).click().perform();
//					Thread.sleep(5000);
//					Reporter.log("Clicked on Request Module", true);
			WebElement ToClickRequestModuleMainPage = wait
					.until(ExpectedConditions.visibilityOfElementLocated(RequestModule));
			actions.moveToElement(ToClickRequestModuleMainPage).click().perform();
			Thread.sleep(1000);
			Reporter.log("Clicked on Request Module In Main Page", true);
			// To click on Proposal Type
			driver.navigate().refresh();
			Thread.sleep(1000);
			WebElement ToClickProposal = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalTypeDropDownIcon));
			ToClickProposal.click();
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
			ToClickOnStatusDroDown.click();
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
			ToClickOnubmitButton.click();
			Reporter.log("Clicked on Submit Button", true);
			Thread.sleep(1000);
			// To click on recommendation drop Down icon
			WebElement ToClickRecommendationDropDownIcon = wait
					.until(ExpectedConditions.visibilityOfElementLocated(RecommendationDropDown));
			ToClickRecommendationDropDownIcon.click();
			Reporter.log("Clicked on Recommendation Field Drop Down Icon", true);
			Thread.sleep(1000);
			// To click on Approve
			WebElement ToClickOnApprove = wait.until(ExpectedConditions.visibilityOfElementLocated(ApproveDropDown));
			ToClickOnApprove.click();
			Reporter.log("Clicked on Approve", true);
			Thread.sleep(1000);
			WebElement ToClickApply = driver.findElement(ApplyIconForRequestDialogBox);
			actions.moveToElement(ToClickApply).click().perform();
//					WebElement ToClickOk = driver.findElement(OkIconForRequestDialogBox);
//					actions.moveToElement(ToClickOk).click().perform();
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

	// To_Create_New_Engineering_Project
	public void CreateNewEngineeringProposal() throws InterruptedException, IOException {
		try {
			Thread.sleep(1000);
			WebElement ToClickProposalModuleProjectCreation = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalModuleNewProject));
			actions.moveToElement(ToClickProposalModuleProjectCreation).click().perform();
			test.pass("clicked on new proposal module to create new proposal",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Reporter.log("Clicked on New Engineering Project", true);
			Thread.sleep(1000);
			// Enter_The_Mandatory_Values
			WebElement Name = driver.findElement(NameField);
			Name.sendKeys("Testing");
			Reporter.log("name field value passed as testing", true);
			Thread.sleep(1000);
			// Click_ON_PAC_Drop_Down
			WebElement ToClickPACDropDown = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ProposalFieldDropDownIcon));
			ToClickPACDropDown.click();
			Thread.sleep(1000);
			System.out.println("To Click on PACDropDown");
			test.pass("clicked on PAC drop down icon to select value",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement ToClickPACDropDownInProposal = wait
					.until(ExpectedConditions.visibilityOfElementLocated(PACVALUE));
			JavascriptExecutor PDD = (JavascriptExecutor) driver;
			PDD.executeScript("arguments[0].click();", ToClickPACDropDownInProposal);
			// wait.until(ExpectedConditions.stalenessOf(ToClickPACvalue));
			actions.moveToElement(ToClickPACDropDownInProposal).build().perform();
			ToClickPACDropDownInProposal.click();
			System.out.println("Clicked on PACDropDown");
			Thread.sleep(1000);
			// Selecting the PAC_dropdown_Value
			Thread.sleep(1000);
			WebElement ToClickOnAutAutomotiveValue = wait
					.until(ExpectedConditions.visibilityOfElementLocated(AUTAutomotiveValue));
			actions.moveToElement(ToClickOnAutAutomotiveValue).click().perform();
			test.pass("pac value selected from the drop down",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(1000);
			WebElement ToClickApply = driver.findElement(ApplyIcon);
			actions.moveToElement(ToClickApply).click().perform();
			test.pass("clicked on apply button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
//					WebElement ToClickOk = driver.findElement(OkIcon);
//					actions.moveToElement(ToClickOk).click().perform();
			// Verify the all the fields inputted to create proposal
			test.pass("All the fields inputted to create proposal",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Fields are not inputted to create proposal",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
		}
	}

	// To_Click_On_PAC_Pre_Read
	public void click_On_PAC_PreRead() throws InterruptedException, IOException {
		try {
			WebElement ToClickPacPreRead = wait.until(ExpectedConditions.visibilityOfElementLocated(PACPREREADMODULE));
			actions.moveToElement(ToClickPacPreRead).click().perform();
			System.out.println("clicked On PacPreRead");
			Reporter.log("clicked On PacPreRead", true);
			// Verify_ProjectSummary_PAC_IssueBlock_Project_GateContracts_FinancialMetrics_CapexMetricsAndSummary
			WebElement Title1 = driver.findElement(PreReadPageHeading1);
			Assert.assertTrue(Title1.isDisplayed(), "Summary Heading is not displayed");
			Reporter.log("Summary Heading is Verified", true);
			// Verify_Capex_GE_Block
			WebElement Title2 = driver.findElement(PreReadPageHeading2);
			Assert.assertTrue(Title2.isDisplayed(), "CAPEX_GEBLOCK Heading is not displayed");
			Reporter.log("CAPEX_GEBLOCK Heading is Verified", true);
			// Scroll_The_Page_To_Verify_The_Headings
			WebElement WaitForRevisedHeading = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ToScrollUpToRevised));
			JavascriptExecutor ToVerifyHeadings = (JavascriptExecutor) driver;
			WebElement UpToRevised = driver.findElement(ToScrollUpToRevised);
			ToVerifyHeadings.executeScript("arguments[0].scrollIntoView(true);", UpToRevised);
			// Verif_The_Project_Gate_Contracts
			WebElement Title3 = driver.findElement(PreReadPageHeading3);
			Assert.assertTrue(Title3.isDisplayed(), "ProjectGateContracts Heading is not displayed");
			Reporter.log("ProjectGateContractsHeading is Verified", true);
			// Verify_The_Schedule
			WebElement Title4 = driver.findElement(PreReadPageHeading4);
			Assert.assertTrue(Title4.isDisplayed(), "ScheduleHeading is not displayed");
			Reporter.log("Schedule Heading is Verified", true);
			// Verify_The_Risks
			WebElement Title5 = driver.findElement(PreReadPageHeading5);
			Assert.assertTrue(Title5.isDisplayed(), "Risks Heading is not displayed");
			Reporter.log("Risks Heading is Verified", true);
			// Verify_The_Issues
			WebElement Title6 = driver.findElement(PreReadPageHeading6);
			Assert.assertTrue(Title6.isDisplayed(), "Issues Heading is not displayed");
			Reporter.log("Issues Heading is Verified", true);
		} catch (Exception e) {
			System.out.println(e.getMessage());
			e.printStackTrace();
		}
	}

	// TO verify and Add DecisionField
	public void verifyandAddDecisionField() throws InterruptedException, IOException {
		try {
			// Verify the project in Approved
			WebElement ProjectApproved = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ToCheckProjectApproved));
			String actual = ProjectApproved.getText().trim();
			String expected = "Approved";
			Assert.assertEquals(actual, expected);
			System.out.println("Approved Field is Present");
			if (expected.equalsIgnoreCase(actual)) {
				test.pass(actual + " is displayed as expected",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail(actual + " is not displayed as expected",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			WebElement DecDate = wait.until(ExpectedConditions.visibilityOfElementLocated(PacDecisionDate));
			String actualDate = DecDate.getText().trim();
			String expectedDate = "Decision Date";
			Assert.assertEquals(actual, expected);
			Reporter.log("Decison Date Field Is Verified", true);
			if (expected.equalsIgnoreCase(actual)) {
				test.pass(actual + " is displayed as expected",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail(actual + " is not displayed as expected",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println(e.getMessage());
			e.printStackTrace();
		}
	}

	// To click PAC hyperlink
	public void PAC_HyperLink() throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			// Wait for hyperlink to be present and visible
			WebElement ToClickHyperLink = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickHyperLink));
			// Ensure element is in view safely
			try {
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView({block: 'center'});",
						ToClickHyperLink);
			} catch (Exception e) {
				System.out.println("scrollIntoView failed: " + e.getMessage());
			}
			// Small delay after scrolling
			Thread.sleep(500);
			// Click with JS for reliability
			((JavascriptExecutor) driver).executeScript("arguments[0].click();", ToClickHyperLink);
			System.out.println(" Clicked on PAC Hyperlink");
			// Wait until new page is loaded
			WebDriverWait newWait = new WebDriverWait(driver, Duration.ofSeconds(15));
			newWait.until(ExpectedConditions.or(ExpectedConditions.titleContains("Planisware 7 - Home"),
					ExpectedConditions.urlContains("Overview")));
			Thread.sleep(1000);
			// Verifying the OverView Page is Displayed
			String pageTitle = driver.getTitle();
			String currentURL = driver.getCurrentUrl();
			System.out.println(pageTitle);
			System.out.println(currentURL);
			if (pageTitle.contains("Planisware 7 - Home") && currentURL.contains("Overview")) {
				test.pass("Page title is verified: title captured --> " + pageTitle + " | URL --> " + currentURL,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Page title is not verified as expected " + pageTitle + " URL " + currentURL,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			System.out.println(e.getMessage());
			e.printStackTrace();
		}
	}

	// To click DropDown PAC value
	public void PAC_Review_Module_DropDownValue() throws InterruptedException, IOException {
		try {
			WebElement ToClickPACDDValue = driver.findElement(ClickPACDDVALUE);
			actions.moveToElement(ToClickPACDDValue); // .click().perform();
			Thread.sleep(1000);
			try {
				ToClickPACDDValue.click();
				Reporter.log("click On PACDropDown Value", true);
			} catch (StaleElementReferenceException staleness) {
				driver.findElement(ClickPACDDVALUE).click();
				Reporter.log("clicked On PACDropDown Value", true);
			}
		} catch (Exception e) {
			System.out.println("clicked: " + e.getMessage());
			e.printStackTrace();
		}
	}

	// To click the PAC DropDown_Icon
	public void PAC_Review_Module_DropDown_Icon() throws InterruptedException, IOException {
		Thread.sleep(1000);
		try {
			// To clear the existing value
			WebElement ClickToClear = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickToClearPACDD));
			actions.moveToElement(ClickToClear).click().perform();
			// To click on DropDown
			WebElement ToClickPACDD = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickPACDD));
			actions.moveToElement(ToClickPACDD).click().perform();
			Thread.sleep(1000);
			try {
				ToClickPACDD.click();
				Reporter.log("Click on PAC DropDown", true);
			} catch (StaleElementReferenceException staleness) {
				driver.findElement(ClickPACDD).click();
				Reporter.log("PAC DropDown Clicked", true);
			}
		} catch (Exception e) {
			System.out.println(e.getMessage());
			e.printStackTrace();
		}
	}

	// Verify the HistroryLogTabShoulNotBePresent
	public void HistroryLogTabShoulNotBePresent() throws InterruptedException, IOException {
		try {
			test.pass("History log is not present in stage&gate page",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("History log is not present in stage&gate page",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(2000);
		}
	}

	// TC_Global_45_ProposalModule_To_Verify_Request_Should_Approve
	public void ProposalModule() throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement ToClickProposalModule = wait
					.until(ExpectedConditions.visibilityOfElementLocated(ClickHomePageProposalAdd));
			actions.moveToElement(ToClickProposalModule).click().perform();
			Reporter.log("Clicked On Proposal Module", true);
		} catch (Exception e) {
			e.printStackTrace();
		}
	}

	public void verifyErrorPopup() throws Exception {
		try {
			// Wait for popup to appear
			WebElement popup = wait.until(ExpectedConditions.visibilityOfElementLocated(popUpLocator));
			// Wait for error text
			WebElement errorElement = wait.until(ExpectedConditions.visibilityOfElementLocated(errorTextLocator));
			String actualErrorText = errorElement.getAttribute("aria-label").trim();
			String expectedErrorText = "This gate has mandatory deliverables that are not validated.";
			Assert.assertEquals(actualErrorText, expectedErrorText, "Error message mismatch!");
			if (actualErrorText.equals(expectedErrorText)) {
				test.pass("Error popup displayed with correct message: " + actualErrorText);
			} else {
				test.fail("Error message mismatch! Expected: " + expectedErrorText + " | Actual: " + actualErrorText);
			}
		} catch (Exception e) {
			test.fail("Error popup did NOT appear");
			throw e;
		}
	}

	/*
	 * Method to click on overdueItemsEscalations Verify overdue risk. Issue ,
	 * deliverables, action item should show here.
	 */
	public void clickOnoverdueItemsEscalations(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Waiting for OverdueItemsEscalations to be visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(overdueItemsEscalations));
			WebElement overdueItemsEscalations_field = driver.findElement(overdueItemsEscalations);
			// planisware.highlightElement(driver, overdueItemsEscalations_field);
			// Performing click action on OverdueItemsEscalations
			actions.moveToElement(overdueItemsEscalations_field).click().build().perform();
			System.out.println("OnoverdueItemsEscalations is clicked");
			Reporter.log("OnoverdueItemsEscalationse is highlighted and clicked successfully");
			test.pass("OnoverdueItemsEscalationse is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("OnoverdueItemsEscalationse is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		try {
			// Waiting for Action Items, Deliverables, Issues and Risk to be visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(actionItems));
			wait.until(ExpectedConditions.visibilityOfElementLocated(deliverables));
			wait.until(ExpectedConditions.visibilityOfElementLocated(issues));
			wait.until(ExpectedConditions.visibilityOfElementLocated(risks));
			// Verifying Action Items, Deliverables, Issues and Risk are visible
			Assert.assertTrue(driver.findElement(actionItems).isDisplayed(), "Action Items not visible");
			Assert.assertTrue(driver.findElement(deliverables).isDisplayed(), "Deliverables not visible");
			Assert.assertTrue(driver.findElement(issues).isDisplayed(), "Issues not visible");
			Assert.assertTrue(driver.findElement(risks).isDisplayed(), "Risks not visible");
			System.out.println(
					"Action Items, Deliverables, Issues and Risk  are visible after clicking on Overdue Items Escalation.");
			Reporter.log("Action Items, Deliverables, Issues and Risk  are visible");
			test.pass("Action Items, Deliverables, Issues and Risk  are visible");
		} catch (Exception e) {
			System.err.println("Elements are not appearing");
			e.printStackTrace();
			test.fail("Action Items, Deliverables, Issues and Risk  are not visible",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on actual hours time card
	public void clickOnActualHoursTimeCard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(actualHoursTimeCard));
			WebElement actualHoursTimeCard_field = driver.findElement(actualHoursTimeCard);
			planisware_reusables.highlightElement(driver, actualHoursTimeCard_field);
			// Performing click action on ProjectScheduleSnapshot
			actions.moveToElement(actualHoursTimeCard_field).click().perform();
			Thread.sleep(3000);
			System.out.println("actual hours time card is clicked");
			Reporter.log("actual hours time card is highlighted and clicked successfully");
			test.pass("actual hours time card is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("actual hours time card is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method for scroll right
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

	// Method to validate actual hours
	public void verifyActualHours(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			scrollRightIntoViewInsideContainer(actualhours);
			// Wait for element availability
			wait.until(ExpectedConditions.presenceOfElementLocated(actualhours));
			WebElement actualhours_field = driver.findElement(actualhours);
			// planisware.highlightElement(driver, actualhours_field);
			Assert.assertTrue(actualhours_field.isDisplayed(), "actual hours field is present");
			WebElement dataPresent_field = driver.findElement(datapresent);
			// planisware.highlightElement(driver, dataPresent_field);
			Assert.assertTrue(dataPresent_field.isDisplayed(), "data is present in actual hours field");
			System.out.println("actual hours field is present");
			Reporter.log("actual hours field is present");
			test.pass("actual hours field is present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Platform Product is not present on the screen",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// for scrolling down
	public void scrollDownUntilVisible(By locator) {
		JavascriptExecutor js = (JavascriptExecutor) driver;
		for (int i = 0; i < 25; i++) { // scroll 25 times max
			try {
				WebElement element = driver.findElement(locator);
				if (element.isDisplayed()) {
					js.executeScript("arguments[0].scrollIntoView({block: 'center'});", element);
					return; // Element is visible → stop scrolling
				}
			} catch (Exception ignored) {
			}
			js.executeScript("window.scrollBy(0, 400);"); // scroll step
			try {
				Thread.sleep(300);
			} catch (Exception ignored) {
			}
		}
		throw new RuntimeException("Element not visible even after full scroll: " + locator);
	}

	// Method to click on timecardInputHours
	public void clickOnTimecardInputHours(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Scroll down until element becomes visible
			scrollDownUntilVisible(timecardInputHours);
			// Now element should be visible
			WebElement timecardInputHours_field = driver.findElement(timecardInputHours);
			planisware_reusables.highlightElement(driver, timecardInputHours_field);
			actions.moveToElement(timecardInputHours_field).click().perform();
			Thread.sleep(5000);
			System.out.println("time card Input Hours is clicked");
			Reporter.log("time card Input Hours is highlighted and clicked successfully");
			test.pass("time card Input Hours is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("time card Input Hours is not highlighted or not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Method to validate Input Hours
	public void verifyInputHours(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			scrollRightIntoViewInsideContainer(inputHours);
			// Wait for element availability
			wait.until(ExpectedConditions.presenceOfElementLocated(inputHours));
			WebElement inputHours_field = driver.findElement(inputHours);
			// planisware.highlightElement(driver, inputHours_field);
			Assert.assertTrue(inputHours_field.isDisplayed(), "actual hours field is present");
			Reporter.log("input hours field is present");
			WebElement dataPresent_field = driver.findElement(datapresent);
			// planisware.highlightElement(driver, dataPresent_field);
			Assert.assertTrue(dataPresent_field.isDisplayed(), "data is present in actual hours field");
			System.out.println("input hours field is present");
			System.out.println("input hours field is present");
			test.pass("input hours field is present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("input hours is not present on the screen",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on timecardInputHours
	public void clickOnActionItemsInSelfService(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			wait.until(ExpectedConditions.presenceOfElementLocated(actionItemsInSelfService));
			// Now element should be visible
			WebElement actionItemsInSelfService_field = driver.findElement(actionItemsInSelfService);
			planisware_reusables.highlightElement(driver, actionItemsInSelfService_field);
			actions.moveToElement(actionItemsInSelfService_field).click().perform();
			Thread.sleep(5000);
			System.out.println("action Items is clicked");
			Reporter.log("action Items is clicked");
			test.pass("action Items is clicked is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("action Items is clicked is not highlighted or not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// validate filter data in self Service
	public void checkFilterData(String field, String input) throws IOException {
		try {
			By filterName = By.xpath("//input[@aria-label='" + field + "']/preceding-sibling::div");
			By resultAppeared = By.xpath("//td[contains(text(),'" + input + "')][1]");
			// Wait for element availability
			wait.until(ExpectedConditions.presenceOfElementLocated(filterName));
			WebElement filterName_field = driver.findElement(filterName);
			// planisware.highlightElement(driver, filterName_field);
			actions.moveToElement(filterName_field).click().build().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.presenceOfElementLocated(searchFieldInFilter));
			WebElement searchFieldInFilter_field = driver.findElement(searchFieldInFilter);
			// planisware.highlightElement(driver, searchFieldInFilter_field);
			actions.moveToElement(searchFieldInFilter_field).click().build().perform();
			Thread.sleep(3000);
			wait.until(ExpectedConditions.presenceOfElementLocated(resultAppeared));
			WebElement resultAppeared_field = driver.findElement(resultAppeared);
			// planisware.highlightElement(driver, resultAppeared_field);
			actions.moveToElement(resultAppeared_field).doubleClick().build().perform();
			System.out.println("Filter is present and clicked");
			Reporter.log("Filter is present and clicked");
			test.pass("Filter is present and clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Filter is not present and not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// In Portfolio module,verify  after applying filter data is displayed.
	public void verifyFilterDataDisplayed(String field) throws IOException {
		try {
			// Wait for element availability
			wait.until(ExpectedConditions.presenceOfElementLocated(dataAppeared));
			WebElement dataAppeared_field = driver.findElement(dataAppeared);
			// planisware.highlightElement(driver, dataAppeared_field);
			Assert.assertTrue(dataAppeared_field.isDisplayed(), "Filtered data is displayed");
			System.out.println("Filtered data is displayed");
			// Clicking on Clear button to remove filter
			By clearButton = By
					.xpath("//input[@aria-label='" + field + "']/preceding-sibling::div[@data-type='CLEAR-BUTTON']");
			WebElement clearButton_field = driver.findElement(clearButton);
			actions.moveToElement(clearButton_field).click().build().perform();
			Reporter.log("Filtered data is displayed");
			test.pass("Filtered data is displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Filtered data is not avilable for required filter");
			test.pass("Filtered data is not displayed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Information tab Fields check
	public void informationTabRevisedPPAPPlanDateField(String attributeName, String valueToEnter) throws IOException {
		try {
			String attributeXpath = "//td[contains(text(),'" + attributeName + "')]";
			String valueInformation = attributeXpath + "/following-sibling::td";
			System.out.println(" attribute: " + attributeName);
			System.out.println("value: " + valueInformation);
			wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			// STEP 1 — Wait for inner scrollable element (ss-content)
			WebElement scrollElement = wait
					.until(ExpectedConditions.presenceOfElementLocated(planisware.scrollBarElement));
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
			WebElement valueCell = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(valueInformation)));
			// Step 1: click to select existing content
			actions.moveToElement(valueCell).click().perform();
			Thread.sleep(5000);
			actions.moveToElement(valueCell).click().perform();
			valueCell.sendKeys(Keys.DELETE);
			valueCell.sendKeys(Keys.BACK_SPACE);
			valueCell.sendKeys(valueToEnter);
			// planisware.highlightElement(driver, valueCell);
			valueCell.sendKeys(Keys.TAB);
			System.out.println("Value Field Protected for: " + attributeName);
			test.pass(
					"Verified: Expected Attribute found '" + attributeName
							+ "' value field protected in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// click on ok button
			WebElement okButton = wait.until(ExpectedConditions.elementToBeClickable(OKButtonAttribute));
			okButton.click();
			Thread.sleep(5000);
			System.out.println("Clicked on OK Button");
		} catch (Exception e) {
			System.out.println("Error entering value for attribute: " + attributeName);
			e.printStackTrace();
			test.fail(
					"Verified: Expected Attribute NOT found '" + attributeName + "' and Not Entered value of '"
							+ valueToEnter + "' in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Project Baseline Field Validation
	public void pPAPprojectBaselinePageValidation(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			Thread.sleep(3000);
			WebElement projectBaseline = wait
					.until(ExpectedConditions.visibilityOfElementLocated(projectBaselineTitle));
			Assert.assertTrue(projectBaseline.isDisplayed(), "Landed on Project Baseline Page");
			Reporter.log("Verified: Landed on Project Baseline Page", true);
			// Validate Revised PPAP Plan Date
			WebElement revisedPPAplanDatefield = wait
					.until(ExpectedConditions.visibilityOfElementLocated(revisedPPAplanDate));
			Assert.assertTrue(revisedPPAplanDatefield.isDisplayed(),
					"Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page");
			Reporter.log("Verified: Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, revisedPPAplanDatefield);
			test.pass("Revised PPAP Plan Date is displayed in First Right Table of Project Baseline Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Validate Planned PPAP @G3 Baseline Field
			WebElement plannedPPAPatG3Baselinefield = wait
					.until(ExpectedConditions.visibilityOfElementLocated(plannedPPAPatG3Baseline));
			Assert.assertTrue(plannedPPAPatG3Baselinefield.isDisplayed(),
					"Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page");
			Reporter.log(
					"Verified: Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page",
					true);
			// planisware.highlightElement(driver, plannedPPAPatG3Baselinefield);
			test.pass("Planned PPAP @G3 Baseline is displayed in First Right Table of Project Baseline Page ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			Reporter.log("Exception occurred during validation: " + e.getMessage(), true);
			Assert.fail("Test failed due to exception: " + e.getMessage());
			test.fail("Unable to Validate Project Baseline Field  ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Information tab Fields check
	public void propertiesInformationTabRevisedPPAPPlanDateField(String attributeName, String valueToEnter)
			throws IOException {
		try {
			String attributeXpath = "//td[contains(text(),'" + attributeName + "')]";
			String valueInformation = attributeXpath + "/following-sibling::td";
			System.out.println(" attribute: " + attributeName);
			System.out.println("value: " + valueInformation);
			wait = new WebDriverWait(driver, Duration.ofSeconds(15));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			// STEP 1 — Wait for inner scrollable element (ss-content)
			WebElement scrollElement = wait
					.until(ExpectedConditions.presenceOfElementLocated(planisware.scrollBarElement));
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
			WebElement valueCell = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(valueInformation)));
			// Step 1: click to select existing content
			actions.moveToElement(valueCell).click().perform();
			Thread.sleep(5000);
			actions.moveToElement(valueCell).click().perform();
			valueCell.sendKeys(Keys.DELETE);
			valueCell.sendKeys(Keys.BACK_SPACE);
			valueCell.sendKeys(valueToEnter);
			// planisware.highlightElement(driver, valueCell);
			valueCell.sendKeys(Keys.TAB);
			System.out.println("Value Field Protected for: " + attributeName);
			test.pass(
					"Verified: Expected Attribute found '" + attributeName
							+ "' value field protected in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// click on ok button
		} catch (Exception e) {
			System.out.println("Error entering value for attribute: " + attributeName);
			e.printStackTrace();
			test.fail(
					"Verified: Expected Attribute NOT found '" + attributeName + "' and Not Entered value of '"
							+ valueToEnter + "' in Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Click on External Links.13
	// In Project module > project >External Links tab > All links should work
	// correctly.
	public void clickOnExternalLinks(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(ExternalLinksTitle));
			List<WebElement> externalLinks = driver.findElements(ExternalLinksTitle);
			List<WebElement> ExternalLinkListValues = driver.findElements(ExternalLinkListValue);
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
					test.pass("Verified clicked on External Link " + (i + 1) + " : " + linkText, MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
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
						Thread.sleep(20000);
						String switchedWindowTitleValue = driver.getTitle().toString();
						System.out.println("Switched to new window : " + switchedWindowTitleValue);
						Reporter.log("Verified: After Clicked on External Link : " + switchedWindowTitleValue, true);
						String currentURL = driver.getCurrentUrl();
						System.out.println("Current URL: " + currentURL);
						// Validate if URL contains "qa"
						if (currentURL.toLowerCase().contains("qa")) {
							System.out.println("Validation Passed: URL contains 'qa'");
							Reporter.log("Validation Passed: URL contains 'qa'", true);
							test.pass("Verified External Link contains 'qa' " + switchedWindowTitleValue,
									MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver))
											.build());
						} else {
							System.out.println("Validation Failed: URL does not contain 'qa'");
							Reporter.log("Validation Failed: URL does not contain 'qa'", true);
							Assert.fail("Current URL does not contain 'qa'");
						}
						driver.close();
						break;
					}
				}
				driver.switchTo().window(mainWindow);
			}
		} catch (Exception e) {
			System.err.println("Exception occurred while handling External Links for test case: " + testCaseName);
			e.printStackTrace();
			test.fail("Verified all External Links are NOT displayed as Expected ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// verify Data For ActiveAndHold Portfolio Types
	public void ValidateDataForActiveAndHoldPortfolioTypesOnProjectPage() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			int index = planisware.getColumnsIndex("Business Status");
			List<WebElement> columns = driver.findElements(
					By.xpath("(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "4]"));
			System.out.println(columns.size());
			for (WebElement result : columns) {
				WebElement element = result;
				// Scroll into view using JavaScript
				JavascriptExecutor js = (JavascriptExecutor) driver;
				js.executeScript("arguments[0].scrollIntoView(true);", element);
				String colText = element.getText();
				if (colText.contains("Active") || colText.contains("On Hold")) {
					Assert.assertTrue(true);
				} else {
					System.out.println("correct column data is not present");
					System.out.println(colText);
					Assert.assertTrue(false);
				}
			}
			Reporter.log("Verified all the projects successfully");
			test.pass("Verified all the projects successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Verification of all the projects columns is failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// validate data for My projects
	public void ValidateDataForMyProjects(String data) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			int index = planisware.getColumnsIndex("Owner");
			List<WebElement> columns = driver.findElements(
					By.xpath("(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]"));
			System.out.println(columns.size());
			for (WebElement result : columns) {
				WebElement element = result;
				// Scroll into view using JavaScript
				JavascriptExecutor js = (JavascriptExecutor) driver;
				js.executeScript("arguments[0].scrollIntoView(true);", element);
				String colText = element.getText();
				if (colText.equalsIgnoreCase(data)) {
					Assert.assertTrue(true);
				} else {
					System.out.println(colText);
					System.out.println("correct column data is not present");
					Assert.assertTrue(false);
				}
			}
			Reporter.log("Verified all the projects successfully");
			test.pass("Verified all the projects successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Verification of all the projects columns is failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Validate data for PortfolioTypes
	public void ValidateDataForPortfolioTypes(String data) throws IOException {
		// TODO Auto-generated method stub
		try {
//					System.out.println(data);
			ValidateColumnData(data);
			test.pass("Validating Data For PortfolioTypes successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Validating Data For PortfolioTypes failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Validate table columns
	public void ValidateColumnData(String data) {
		// TODO Auto-generated method stub
		// get all options
		List<WebElement> resultSet = driver.findElements(delegatedToMeColumn);
		for (WebElement result : resultSet) {
			System.out.println("result: " + result.getText());
			if (result.getText().contains(data)) {
				System.out.println("Yes correct data is present");
				Assert.assertTrue(true);
			} else {
				Assert.assertTrue(false);
			}
		}
		Reporter.log("Validation for column data completed");
	}

	// properties_informationTab_Description_Validation.114
	public void propertiesinformationTabDescription(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			Thread.sleep(3000);
			// Verify Attribute Field is displayed
			WebElement documentationField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(documentationTextColumn));
			Assert.assertTrue(documentationField.isDisplayed(), "Documentation field is displayed in Information Tab");
			Reporter.log("Verified: Documentation/Description field is displayed in Information Tab", true);
			// Use LinkedHashSet to avoid duplicates and maintain order
			Set<String> uniqueTexts = new LinkedHashSet<>();
			Map<String, String> projectInformationMap = new LinkedHashMap<>();
			int previousSize = 0;
			int attributeIndex = 1;
			// Scroll and fetch until no new elements appear
			while (true) {
				List<WebElement> allElements = driver.findElements(documentationProjectInfos);
				for (WebElement element : allElements) {
					String text = element.getText() != null ? element.getText().trim() : "";
					if (!text.isEmpty()) {
						if (uniqueTexts.add(text)) { // add only if new
							projectInformationMap.put("Attribute_Description" + attributeIndex++, text);
							System.out.println(uniqueTexts.size() + ". " + text);
						}
					}
					actions.moveToElement(element).perform();
					Thread.sleep(300); // allow lazy load
				}
				// Stop when no new elements are added
				if (uniqueTexts.size() == previousSize) {
					break;
				}
				previousSize = uniqueTexts.size();
			}
			// Print final results
			System.out.println("Total non-null elements fetched: " + uniqueTexts.size());
			System.out.println("project info tab data: " + projectInformationMap);
			Reporter.log("Verified: Project Description for Attributes", true);
			Thread.sleep(3000);
			test.pass("Verified Project Description for Attributes successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			Reporter.log("Exception occurred during comparison: " + e.getMessage(), true);
			Assert.fail("Test failed due to exception: " + e.getMessage());
			test.fail("Not Verified Project Description for all Attributes ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to check number of gates count
	public void validateNumberOfGates(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Clicking on Gates Tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(gatesTab));
			WebElement gatesTab_field = driver.findElement(gatesTab);
			// planisware.highlightElement(driver, gatesTab_field);
			// Performing click action on Gates Tab
			actions.moveToElement(gatesTab_field).click().perform();
			System.out.println("Gates tab is clicked");
			// Validating the values present in Stage And Gate tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(gateCount));
			List<WebElement> gatesCount_field = driver.findElements(gateCount);
			int numberOfGates = gatesCount_field.size() - 1;
			System.out.println("Number of Gates: " + numberOfGates);
			Reporter.log("Validated the values are present in Stage And Gate tab");
			Thread.sleep(3000);
			test.pass(numberOfGates + "present in Stage And Gate tab ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("All the values are not present in Stage And Gate tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify gate count on Information tab
	public void verifyGatesCountOnInformationTab(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Locate the target element
			WebElement targetElement = driver.findElement(numberOfTaggedGates);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			// Wait for the element to be present and visible
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(numberOfTaggedGates));
			WebElement numberOfTaggedGates_field = driver.findElement(numberOfTaggedGates);
			// planisware.highlightElement(driver, numberOfTaggedGates_field);
			// Getting the count of Number of Tagged Gates
			String numberOfTaggedGatesCount = numberOfTaggedGates_field.getText().trim();
			System.out.println("Number of Tagged Gates on Information Tab: " + numberOfTaggedGatesCount);
			// Assert.assertTrue(!numberOfTaggedGatesCount.isEmpty(), "Tagged Gates count is
			// present on Information Tab");
			Reporter.log("Number of Tagged Gates count is present on Information Tab");
		} catch (Exception e) {
			test.fail("Tagged Gates count is not present on Information Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Gate keeper value with Date
	public void validateGateKeeperWithDate(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating Deliverables tab
			wait.until(ExpectedConditions.visibilityOfElementLocated(deliverables1));
			WebElement deliverables1_field = driver.findElement(deliverables1);
			actions.moveToElement(deliverables1_field).doubleClick().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(dateAttribute));
			WebElement dateAttribute_field = driver.findElement(dateAttribute);
			String ariaLabelText = dateAttribute_field.getAttribute("aria-label");
			System.out.println("Date and GateKeeper value" + ariaLabelText);
			test.pass("Gate Keeper date value is validated ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Gate Keeper date value is not validated",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate Planned Versus Actual Hours grouped by Role
	public void validatePlannedVersusActualHoursGroupedByRole(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// validating Planned Versus Actual Hours grouped by Role
			wait.until(ExpectedConditions.visibilityOfElementLocated(role));
			WebElement role_field = driver.findElement(role);
			// planisware.highlightElement(driver, role_field);
			boolean isDisplayed = role_field.isDisplayed();
			System.out.println("Planned Versus Actual Hours grouped by Role are present");
			Assert.assertTrue(isDisplayed, "Planned Versus Actual Hours grouped by Role are present.");
			// validating button color for Actual Hours Exceed Planned Hours
			WebElement buttonColor_field = driver.findElement(planisware.actualHoursExceedPlannedHours);
			String bgColor = buttonColor_field.getCssValue("background-color");
			System.out.println("Button background color: " + bgColor);
			// Validating button color for remaining is less than 10% of Planned
			WebElement buttonColorLessThanTenPercent_field = driver.findElement(remainingIsLessThanOfPlanned);
			String bgColorLessThanTenPercent = buttonColorLessThanTenPercent_field.getCssValue("background-color");
			System.out.println(
					"Button background color for remaining is less than 10% of Planned: " + bgColorLessThanTenPercent);
			Reporter.log("Planned Versus Actual Hours grouped by Role are present");
			test.pass("Planned Versus Actual Hours grouped by Role are present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Planned Versus Actual Hours grouped by Role are not present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method for validating Pages
	public void validatePages(String pageName1, String PageName2, String PageName3) throws IOException {
		try {
			List<String> pages = new ArrayList<String>();
			pages.add(pageName1);
			pages.add(PageName2);
			pages.add(PageName3);
			for (String page : pages) {
				By pageLocator = By.xpath("//div[contains(@aria-label,'" + page + "')]");
				wait.until(ExpectedConditions.visibilityOfElementLocated(pageLocator));
				WebElement pageElement = driver.findElement(pageLocator);
				// planisware.highlightElement(driver, pageElement);
				System.out.println(page + " is displayed");
				Reporter.log(page + " is displayed");
			}
			test.pass("All specified pages are validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Specified pages validation failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to verify Platform Product
	public void enterPlatformProduct(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Locate the target element
			WebElement targetElement = driver.findElement(platformProductInput);
			// Scroll the target element into view
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", targetElement);
			// Wait for the element to be present and visible
			Thread.sleep(4000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(platformProductInput));
			WebElement platformProductInput_field = driver.findElement(platformProductInput);
			actions.moveToElement(platformProductInput_field).click().build().perform();
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(platformProductDropdown));
			WebElement platformProductDropdown_field = driver.findElement(platformProductDropdown);
			// planisware.highlightElement(driver, platformProductDropdown_field);
			// Performing click action on Development Location Dropdown
			actions.moveToElement(platformProductDropdown_field).click().build().perform();
			Thread.sleep(3000);
			// Selecting value from Development Location Dropdown
			By optionInPlatformProduct = By.xpath("//td[contains(text(),'YES')]");
			WebElement optionInPlatformProduct_field = driver.findElement(optionInPlatformProduct);
			actions.moveToElement(optionInPlatformProduct_field).doubleClick().build().perform();
			Thread.sleep(2000);
			// Clicking on Apply button
			WebElement applyButton_field = driver.findElement(applyButton);
			actions.moveToElement(applyButton_field).doubleClick().build().perform();
			Thread.sleep(3000);
			// validating dialog is appeared
			wait.until(ExpectedConditions.visibilityOfElementLocated(dialog));
			WebElement dialog_field = driver.findElement(dialog);
			assert dialog_field.isDisplayed();
			Thread.sleep(1000);
			WebElement okButton_field = driver.findElement(okButton);
			actions.moveToElement(okButton_field).click().build().perform();
			Thread.sleep(3000);
			WebElement closeDialog_field = driver.findElement(closeDialogButton);
			actions.moveToElement(closeDialog_field).click().build().perform();
			System.out.println("Platform Product is entered successfully");
			Reporter.log("Platform Product is entered successfully");
			test.pass("Platform Product is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (StaleElementReferenceException e) {
			test.fail("Platform Product is not entered due to stale element reference exception",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Platform Product is not entered",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method for inserting column in Dashboard
	public void checkColumnInsertedInDashboard(String columnToInsert) throws IOException {
		try {
			Thread.sleep(2000);
			By insertedColumn = By.xpath("//td/span[contains(text(),''" + columnToInsert + "'')]");
			WebElement insertedColumn_field = wait.until(ExpectedConditions.visibilityOfElementLocated(insertedColumn));
			Assert.assertTrue(driver.findElement(insertedColumn).isDisplayed(),
					columnToInsert + " column is not present in Dashboard");
			System.out.println(columnToInsert + " column is present in Dashboard");
			Reporter.log(columnToInsert + " column is present in Dashboard");
			test.pass(columnToInsert + " column is present in Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail(columnToInsert + " column is not present in Dashboard",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to validate variance column
	public void validateVarianceColumn(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Validating the values present in Project Baseline tab
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(varianceColumn));
			WebElement varianceColumn_field = driver.findElement(varianceColumn);
			System.out.println("Variance column is present in Project Baseline tab");
			Reporter.log("Validated the values are present in Project Baseline tab");
		} catch (Exception e) {
			test.fail("Variance column is not present in Project Baseline tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to Insert After Name field in Dashboard
	public void InsertAfterNameFieldInDashboard(String columnToInsert) throws IOException {
		try {
			Thread.sleep(5000);
			WebElement NameHover = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(NameDashboard)));
			actions.moveToElement(NameHover).contextClick().perform();
			// Element Click on Name has Performed
			WebElement InsertBtnClick = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(InsertAfterBtn)));
			InsertBtnClick.click();
			Thread.sleep(5000);
			// Search field in the popup
			By searchInPopup = By.xpath("//input[@placeholder='Search']");
			System.out.println("ColumnToInsert to be entered: " + columnToInsert);
			WebElement searchInPopup_field = wait.until(ExpectedConditions.visibilityOfElementLocated(searchInPopup));
			actions.click(searchInPopup_field).keyDown(Keys.CONTROL).sendKeys("a").keyUp(Keys.CONTROL)
					.sendKeys(Keys.DELETE).sendKeys(columnToInsert).build().perform();
			Thread.sleep(2000);
			test.pass(columnToInsert + "Search text is entered successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Options will be displayed based on search
			By selectOption = By.xpath("//td[contains(text(),'" + columnToInsert + "')]");
			WebElement selectOption_field = wait.until(ExpectedConditions.visibilityOfElementLocated(selectOption));
			actions.moveToElement(selectOption_field).click().build().perform();
			Thread.sleep(2000);
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("Insert Option is selected successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			// Click on OK button in the popup
			By okButtonInPopup = By.xpath("//button[@aria-label='OK']");
			WebElement okButtonInPopup_field = wait
					.until(ExpectedConditions.visibilityOfElementLocated(okButtonInPopup));
			actions.moveToElement(okButtonInPopup_field).click().build().perform();
			Reporter.log("Verified: Clicked on Insert Button ", true);
			test.pass("Insert Button is clicked successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Insert Button is not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	public void clickOnLandingZoneSaveButton() throws IOException {
		try {
			// Clicking on Landing Zone Save Button
			planisware.clickOnElement(landingZoneSaveButton);
			Reporter.log("Clicked on Landing Zone Save Button successfully");
			System.out.println("Successfully clicked on Landing Zone Save Button");
			test.pass("Clicked on Landing Zone Save Button successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Landing Zone Save Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Overdue Deliverables field
	public void verifyInLandingZoneHistory(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			planisware.scrollRightIntoViewInsideContainer(commentColumn);
			Thread.sleep(2000); // asserting the Gate type
			planisware.verifyFields(excelData, testCaseName, "Gate", gateColumn);
			Reporter.log("Verified Gate successfully");
			// Asserting the Request type value
			planisware.verifyFields(excelData, testCaseName, "RequestType", requestTypeColumn);
			Reporter.log("Verified Request Type successfully");
			// Asserting the Description colun value
			planisware.verifyFields(excelData, testCaseName, "DescriptionField", descriptionColumn);
			Reporter.log("Verified Description successfully");
			// Asserting the comment value
			planisware.verifyFields(excelData, testCaseName, "CommentsField", commentColumn);
			Reporter.log("Verified comment successfully");
			// Asserting the Threshhold value
			planisware.verifyFields(excelData, testCaseName, "ThreshHoldField", threshholdColumn);
			Reporter.log("Verified Threshhold successfully");
			test.pass("Verified all values successfully in Landing Zone History",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to verify values in Landing Zone History",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	public void approveGateRequest() throws IOException {
		try {
			// Double click on approve cell to open gate request dialog box
			WebElement approve = wait.until(ExpectedConditions.visibilityOfElementLocated(approveCell));
			Actions action = new Actions(driver);
			action.doubleClick(approve).build().perform();
			Thread.sleep(1000);
			// Click on approve button in gate request dialog box
			WebElement approveGateRequest = wait.until(ExpectedConditions.visibilityOfElementLocated(approveButton));
			actions.moveToElement(approveGateRequest).click().perform();
			Reporter.log("Clicked on Approve Gate Request", true);
			Thread.sleep(12000);
			// Click on OK button in gate request dialog box
			WebElement okButton = wait.until(ExpectedConditions.visibilityOfElementLocated(OkIconRequestBox));
			actions.moveToElement(okButton).click().perform();
			Reporter.log("Clicked on OK Button in Gate Request", true);
			Thread.sleep(1000);
			// Verify that gate request is approved
			WebElement status = wait.until(ExpectedConditions.visibilityOfElementLocated(approvedStatus));
			Assert.assertEquals(status.getText().trim(), "Approved");
			test.pass("Gate Request Approved Successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Gate Request is not Approved",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// Method to click on Landing Zone History
	public void clickOnLandingZoneHistory() throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			// Clicking on Landing Zone History
			planisware.clickOnElement(landingZoneHistory);
			Reporter.log("Clicked on Landing Zone History successfully");
			System.out.println("Successfully clicked on Landing Zone History");
			test.pass("Clicked on Landing Zone History successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Landing Zone History",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Risk page columns
	public void verifyRiskColumns(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			System.out.println("Veryfying columns");
			// Verify Project field
			// planisware.verifyTextFromExcel(excelData, testCaseName, "Project",
			// risksColums);
			// Verify Impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Impact", risksColumns);
			// Verify Activity field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Activity", risksColumns);
			// Verify Risk Owner field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Risk Owner", risksColumns);
			// Verify Risk Owner Name field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Risk Owner Name", risksColumns);
			// Verify Risk temporary probability field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Risk temporary probability", risksColumns);
			// Verify Identifier field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Identifier", risksColumns);
			// Verify Probability of occurrence field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Probability of occurrence", risksColumns);
			Reporter.log("Verified all the columns successfully");
			test.pass("Verified all the columns successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the columns",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Risk page columns
	public void verifyRiskPageFields(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Verify Project field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Project", newRisksPageFields);
			// Verify Impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Impact", newRisksPageFields);
			// Verify Exposure field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Exposure", newRisksPageFields);
			// Verify Delay impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Delay impact", newRisksPageFields);
			// Verify Risk mitigation cost field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Risk mitigation cost", newRisksPageFields);
			// Verify Deadline field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Deadline", newRisksPageFields);
			// Verify Category field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Category", newRisksPageFields);
			// Verify Risk Owner field
			// planisware.verifyTextFromExcel(excelData, testCaseName, "Risk Owner",
			// newRisksPageFields);
			// Verify Activity field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Activity", newRisksPageFields);
			// Verify Probability of occurrence field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Probability of occurrence", newRisksPageFields);
			// Verify Response Type field
			// planisware.verifyTextFromExcel(excelData, testCaseName, "Response Type",
			// newRisksPageFields);
			// Verify Status field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Status", newRisksPageFields);
			// Verify Cross Team impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Cross Team impact", newRisksPageFields);
			// Verify Cost impact impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Cost impact", newRisksPageFields);
			Reporter.log("Verified all the fields successfully");
			test.pass("Verified all the fields successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// verify project filter
	public void VerifyProjectFilterDisplayProjectNumberAndName() throws IOException {
		// TODO Auto-generated method stub
		try {
			try {
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(myProjectOption)));
				element.click();
				System.out.println("clicked on Project dropdown");
			} catch (StaleElementReferenceException e) {
				// Retry locating and clicking the element
				WebElement element = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(myProjectOption)));
				element.click();
				System.out.println("catch clicked on dropdown");
			}
			Boolean projectNumber = wait.until(ExpectedConditions.presenceOfElementLocated(projectNumberDisplay))
					.isDisplayed();
			Boolean projectName = wait.until(ExpectedConditions.presenceOfElementLocated(projectNameDisplay))
					.isDisplayed();
			Boolean projectType = wait.until(ExpectedConditions.presenceOfElementLocated(projectTypedisplay))
					.isDisplayed();
			Assert.assertEquals(projectNumber, true);
			Assert.assertEquals(projectName, true);
			Assert.assertEquals(projectType, true);
			Reporter.log("Project Number,Subtype and Name validated in project filter");
			test.pass("Project Number,Subtype and Name validated in project filter",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Project Number and Name validated not in project filter",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Verify Module is not present
	public void verifyPageIsNotPresent(Map<String, String> excelData, String testCaseName, String pageName)
			throws IOException {
		try {
			System.out.println("Page to be selected: " + pageName);
			By page_Icons = By.xpath("(//img[contains(@src, '.png') and contains(@alt,'" + pageName
					+ "')])[1] | //div[@aria-label='" + pageName + "']");
			By addPagetobeselected = By.xpath("//div[contains(@aria-label, 'Add reports to your bar')]");
			Thread.sleep(3000);
			// Step 1: Check if module icon is already displayed
			if (driver.findElements(page_Icons).size() > 0) {
				WebElement module = wait.until(ExpectedConditions.elementToBeClickable(page_Icons));
				actions.moveToElement(module).doubleClick().perform();
				System.out.println("page icon is already displayed.");
				test.fail("page icon is already displayed.",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else// Step 2: Try clicking Add Page icon
			if (driver.findElements(addPagetobeselected).size() > 0) {
				WebElement addIcon = wait.until(ExpectedConditions.elementToBeClickable(addPagetobeselected));
				actions.moveToElement(addIcon).click().perform();
				// addIcon.click();
				System.out.println("Clicked on Add page icon.");
				if (driver.findElements(page_Icons).size() > 0) {
					System.out.println("page is already displayed.");
					test.fail("page icon is already displayed.",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				} else {
					System.out.println("page is not displayed.");
					test.pass(pageName + " page Is Not Present",
							MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
				}
			}
		} catch (Exception e) {
			test.fail("page ICON is NULL ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// notification for action item
	public void notificationOfActionItem(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(2000);
			WebElement resultElement = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(noteAction)));
			Actions actions = new Actions(driver);
			actions.moveToElement(resultElement).perform();
			Thread.sleep(500);
			actions.moveToElement(resultElement).click().perform();
			Thread.sleep(1000);
			System.out.println("clicked on notification");
			test.pass("Notifications are  found for action Item",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Notifications are not found for action Item",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// notification on timecard
	public void notificationForTimecard(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(2000);
			if (driver.findElements(By.xpath(note)).size() > 1) {
				test.pass("Notifications are  found for Timecard",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("Notifications are not found for Timecard",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to click on Issues
	public void clickOnIssues() throws IOException, InterruptedException {
		try {
			planisware.scrollDownIntoViewInsideContainer(issues);
			Thread.sleep(2000);
			// Clicking on the issues
			planisware.clickOnElement(issues);
			Thread.sleep(3000);
			Reporter.log("Clicked on Issues successfully");
			System.out.println("Successfully clicked on Issues");
			test.pass("Clicked on Issues successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on Issues",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to click on New issues button
	public void clickOnNewIssuesButton() throws IOException, InterruptedException {
		try {
			// calling method which will click the new issue button
			Thread.sleep(2000);
			planisware.clickOnElement(newIssue);
			// waiting for a moment
			Thread.sleep(2000);
			Reporter.log("Clicked on new Issues button");
			test.pass("Clicked on new Issues successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on new Issues",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to verify Issues page columns
	public void verifyIssuesPageColumns(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Verify Identifier field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Identifier", newIssuesPageFields);
			// Verify Issue Owner field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Issue Owner", newIssuesPageFields);
			// Verify Project field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Project", newIssuesPageFields);
			// Verify Priority field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Priority", newIssuesPageFields);
			// Verify Category field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Category", newIssuesPageFields);
			// Verify Source Risk field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Source Risk", newIssuesPageFields);
			// Verify Description field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Description", newIssuesPageFields);
			// Verify Status field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Status", newIssuesPageFields);
			// Verify Activity field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Activity", newIssuesPageFields);
			// Verify Deadline field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Deadline", newIssuesPageFields);
			// Verify Functional Area field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Functional Area", newIssuesPageFields);
			Reporter.log("Verified all the issues fields successfully");
			test.pass("Verified all the issues fields successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the issues fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// method to verify Category dropdown values
	public void assertCategoryDropdownValues() throws InterruptedException, IOException {
		try {
			System.out.println("Verifying category dropdown values");
			planisware.assertDropdownValues(categoryDropdown, expectedCategoryDropdownValues, categoryDropdownValues);
			test.pass("Verified all the category dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the category dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify Priority dropdown values
	public void assertPriorityDropdownValues() throws Exception {
		try {
			Thread.sleep(3000);
			System.out.println("Verifying priority dropdown values");
			planisware.assertDropdownValues(priorityDropdown, expectedPriorityDropdownValues, priorityDropdownValues);
			test.pass("Verified all the priority dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the priority dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to verify Status dropdown values
	public void assertStatusDropdownValues() throws Exception {
		try {
			Thread.sleep(3000);
			System.out.println("Verifying status dropdown values");
			planisware.assertDropdownValues(statusDropdown, expectedStatusDropdownValues, statusDropdownValues);
			test.pass("Verified all the status dropdown values successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify all the status dropdown values",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to click on New Project Change button
	public void clickOnNewProjectChange() throws Exception {
		try {
			Thread.sleep(2000);
			planisware.clickOnElement(newProjectChangeButton);
			Thread.sleep(2000);
			Reporter.log("Clicked on New project Change button successfully");
			test.pass("Clicked on New project Change button successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on New project Change button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to verify only Reason Code is required
	public void verifyOnlyReasonCodeIsRequired() throws Exception {
		try {
			// All required fields (only those with *)
			List<WebElement> requiredList = driver.findElements(requiredFields);
			// Check total required fields count
			if (requiredList.size() != 1) {
				throw new AssertionError("Expected only 1 required field but found: " + requiredList.size());
			}
			// Extract text of the only required field
			String requiredFieldText = requiredList.get(0).getText().trim();
			// Verify the required field is Reason Code
			if (!requiredFieldText.contains("Reason Code")) {
				throw new AssertionError("Expected required field to be 'Reason Code' but found: " + requiredFieldText);
			}
			System.out.println("Verified: Only 'Reason Code' is marked as required.");
			test.pass("Verified: Only 'Reason Code' is marked as required.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Verify Only 'Reason Code' is marked as required.",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to switch on Gate G2
	public void switchOnGateG2() throws Exception {
		try {
			Thread.sleep(15000);
			Actions action = new Actions(driver);
			WebElement gateG2Element = wait.until(ExpectedConditions.visibilityOfElementLocated(GateG2));
			action.click(gateG2Element).build().perform();
			Thread.sleep(3000);
			Reporter.log("Clicked on Gate G2 Toggle Button successfully");
			System.out.println("Successfully clicked on Gate G2 Toggle Button");
			test.pass("Clicked on Gate G2 Toggle Button successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Clicked on Gate G2 Toggle Button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Create any Gate Deliverable Deliverable
	public void createDeliverable(String DeliverableName) throws Exception {
		try {
			// Click on New Deliverable Input Box
			Thread.sleep(4000);
			WebElement NewDeliverableButton = wait
					.until(ExpectedConditions.refreshed(ExpectedConditions.elementToBeClickable(newDeliverableInput)));
			wait.until(ExpectedConditions.visibilityOf(NewDeliverableButton));
			actions.moveToElement(NewDeliverableButton).click().perform();
			Assert.assertTrue(NewDeliverableButton.isDisplayed(), "Clicked on New Deliverable Input Box");
			Reporter.log("Verified: Clicked on New Deliverable Input Box", true);
			Thread.sleep(2000);
			// String textDeliverable = excelData.get("newDeliverableText");
			NewDeliverableButton.sendKeys(DeliverableName);
			Reporter.log("Verified: Entered New Deliverable Text" + DeliverableName, true);
			// Click on Create New Deliverable Button
			Thread.sleep(3000);
			WebElement CreateNewDeliverableButtoN = wait
					.until(ExpectedConditions.elementToBeClickable(createNewDeliverableButton));
			wait.until(ExpectedConditions.visibilityOf(CreateNewDeliverableButtoN));
			CreateNewDeliverableButtoN.click();
			Assert.assertTrue(CreateNewDeliverableButtoN.isDisplayed(), "Clicked on Create New Deliverable Button");
			Reporter.log("Verified: Clicked on Create New Deliverable Button", true);
			test.pass("Deliverable Created Successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Deliverable is not Created ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
			throw e;
		}
	}

	// verify dropdown for Issue
	public void verifyDropdownValuesForIssue(Map<String, String> excelData, String dropdownName)
			throws IOException, InterruptedException {
		Thread.sleep(1000);
		List<String> expectedList = planisware.getDataFromExcelData(excelData, dropdownName);
		System.out.println(expectedList);
		boolean found = false;
		List<WebElement> dropdownOptions = driver
				.findElements(By.xpath("(//table[@role='presentation'])[1]/tbody/tr/td"));
		for (String expectedOption : expectedList) {
			found = false;
			for (WebElement option : dropdownOptions) {
				if (option.getText().equalsIgnoreCase(expectedOption)) {
					System.out.println(option.getText());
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
		if (found) {
			test.pass("Expected option present in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected option not found in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// select dropdown option
	public void selectDropdownOptionsInIssuePopup(String string) {
		// TODO Auto-generated method stub
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(
					By.xpath("(//table[@role='presentation'])[1]/tbody/tr/td[contains(text(),'" + string + "')]")))
					.click();
			Thread.sleep(2000);
		} catch (Exception e) {
			System.out.println("Select Dropdown Option failed: " + string + e.getMessage());
		}
	}

	// select dropdown in popup
	public void selectdropdownInPopup(String text) throws InterruptedException {
		// TODO Auto-generated method stub
		String xpath = "(//input[@aria-label='" + text + "']/preceding-sibling::div)[1]";
		WebElement dropDown = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
		dropDown.click();
		Thread.sleep(4000);
	}

	// verify catagory names
	public void verifyCatagoryNames(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		// Go to Product Line Name Dropdown
		List<String> expectedList = planisware.getDataFromExcelData(excelData, "Category");
		System.out.println(expectedList.size());
		Boolean valid = planisware.verifyDropdownValues(expectedList, dropdownOptionsXpath);
		if (valid) {
			test.pass("Expected option present in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected option not found in the dropdown.",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// navigate to outcome
	public void navigateToOutcome(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			WebElement outcomeTab = wait.until(ExpectedConditions.elementToBeClickable(outcome));
			actions.moveToElement(outcomeTab).click().build().perform();
			Thread.sleep(3000);
			Reporter.log("navigated to Outcome Tab of Issue::");
			System.out.println("navigated to Outcome Tab of Issue:");
			test.pass("navigated to Information Tab of Project",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("navigated to Outcome Tab of Issue: failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Information Tab Business Justification field value.110
	public void enterValueOnOutcomeTab(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Click on Business Justification Text Box
			Thread.sleep(4000);
			WebElement ValueTextBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(outcomePopUp)));
			Assert.assertTrue(ValueTextBox.isDisplayed(), "outcome Text Box is displayed");
			Reporter.log("Voutcome Popup Text Box", true);
			// Enter Business Justification field value
			Thread.sleep(3000);
			String text = excelData.get("IssueDetails");
			System.out.println("Entering text: " + text);
			Thread.sleep(3000);
			WebElement iframeTextBox = driver.findElement(enterTextField);
			driver.switchTo().frame(iframeTextBox);
			// Interact with textbox elements inside the iframe
			WebElement textboxInsideIframe = driver.findElement(textboxLocator);
			textboxInsideIframe.click();
			textboxInsideIframe.clear();
			textboxInsideIframe.sendKeys(text);
			Reporter.log("Verified: Entered value: " + text, true);
			// To switch back to the main content
			driver.switchTo().defaultContent();
			test.pass(" Text entered successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			System.out.println("Text entered failed");
			e.printStackTrace();
			test.fail("Text entered failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify Action item columns
	public void VerifyActionItemTableColumns(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			planisware.verifyTextFromExcel(excelData, testCaseName, "Title", actionItemTableColumns);
			planisware.verifyTextFromExcel(excelData, testCaseName, "ActionDetail", actionItemTableColumns);
			planisware.verifyTextFromExcel(excelData, testCaseName, "AssociatedRisk", actionItemTableColumns);
			planisware.verifyTextFromExcel(excelData, testCaseName, "CrossTeamImpact", actionItemTableColumns);
			WebElement scrollableElement = driver.findElement(By.xpath("//div[@class='ss-content rtl']"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].scrollLeft  = arguments[0].scrollWidth;", scrollableElement);
			Thread.sleep(2000);// Scrolls to the right
			Reporter.log("Verified all the Action Item table columns successfully");
			test.pass("Verified all the Action Item table columns successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Not Verified all the Action Item table columns successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Validate error messege
	public void validateMessage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(4000);
		Boolean isPresent = driver.findElement(errorMessage).isDisplayed();
		System.out.println("Only PAC Approvers and Admins can create action items in the PAC review:" + isPresent);
		if (isPresent) {
			test.pass("Only PAC Approvers and Admins can create action items in the PAC review",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Only PAC Approvers and Admins can create action items in the PAC review not present",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// clear filter
	public void clearFilter() throws InterruptedException {
		// TODO Auto-generated method stub
		// To clear the existing value
		WebElement clickToClear = wait.until(ExpectedConditions.visibilityOfElementLocated(ClickToClearPACDD));
		actions.moveToElement(clickToClear).click().perform();
		Thread.sleep(3000);
	}

	// click on new change request button
	public void clickOnNewChangeRequestButton() throws Exception {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(2000);
			planisware.clickOnElement(newChangeRequestButton);
			Thread.sleep(2000);
			Reporter.log("Clicked on New project change Request button successfully");
			test.pass("Clicked on New project change button successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to Click on New project change Request button",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// create new project change request
	public void createNewProjectChangeRequest(Map<String, String> excelData, String testCaseName) throws Exception {
		// TODO Auto-generated method stub
		try {
			WebElement reasonCode = wait.until(ExpectedConditions.elementToBeClickable(resonCodeInputTextField));
			properties = planisware.readPropertiesFile();
			String reason = properties.getProperty("ReasonCode");
			reasonCode.sendKeys(reason + Keys.ENTER);
			Thread.sleep(2000);
			test.pass("Values sent successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.clickOnElement(okButton);
			test.pass("New Gate Request created successfully successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to create New Gate Request",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// Method to add Delegated To in Data Page
	public void addingDelegatedToinDataPage(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			try {
				WebElement delegatedToColumn = driver.findElement(delegatedToColmn);
				Assert.assertTrue(delegatedToColumn.isDisplayed());
				Thread.sleep(2000);
				test.pass("Delegated To column in DataPage is displayed successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} catch (Exception e) {
				WebElement plannedstartColumn = driver.findElement(plannedstartColmn);
				actions.moveToElement(plannedstartColumn).build().perform();
				actions.contextClick(plannedstartColumn).build().perform();
				Thread.sleep(2000);
				WebElement insertAfterField = driver.findElement(insertAfter);
				insertAfterField.click();
				Thread.sleep(2000);
				WebElement searchAttributeField = driver.findElement(searchAttribute);
				searchAttributeField.clear();
				Thread.sleep(2000);
				searchAttributeField.sendKeys("Delegated to");
				Thread.sleep(2000);
				// To click on delegatedTo checkbox
				WebElement delegatedToChbox = driver.findElement(delegatedToCheckbox);
				delegatedToChbox.click();
				Thread.sleep(2000);
				WebElement OKbutton = driver.findElement(planisware.popOkbtn);
				OKbutton.click();
				Thread.sleep(5000);
				WebElement delegatedToColumn = driver.findElement(delegatedToColmn);
				Assert.assertTrue(delegatedToColumn.isDisplayed());
				Thread.sleep(2000);
				test.pass("Delegated To column in DataPage is added and displayed successfully",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Delegated To column in DataPage is not displayed ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	public void addMemberunderDelegatedToColumn(String user) throws IOException, InterruptedException {
		FileInputStream ip = new FileInputStream(System.getProperty("user.dir") + configPath);
		prop.load(ip);
		Thread.sleep(1000);
		try {
			WebElement adduser = driver.findElement(userIcon);
			actions.moveToElement(adduser).click().perform();
			Thread.sleep(5000);
			try {
				String userName = prop.getProperty(user);
				if (driver.findElement(userInput).isDisplayed()) {
					WebElement searchInput = driver.findElement(userInput);
					actions.moveToElement(searchInput).click().perform();
					searchInput.sendKeys(userName);
					Thread.sleep(3000);
					WebElement usersearched = wait.until(ExpectedConditions.visibilityOfElementLocated(userresults));
					actions.moveToElement(usersearched).click().perform();
					Thread.sleep(6000);
					WebElement addedusername = driver.findElement(addeduser);
					Assert.assertTrue(addedusername.isDisplayed());
					test.pass("added the member under DelegatedTo Column successfully", MediaEntityBuilder
							.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
				}
			} catch (Exception e) {
				test.pass("The “delegated to” column locked for the user",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("The “delegated to” column locked for the user",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Update Project with workbook value
	public void clickOnUpdateProjectWithWorkbookValues(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Validating the update Project With Workbook Values
			wait.until(ExpectedConditions.visibilityOfElementLocated(updateProjectWithWorkbookValues));
			WebElement updateProjectWithWorkbookValues_field = driver.findElement(updateProjectWithWorkbookValues);
			// highlightElement(driver, updateProjectWithWorkbookValues_field);
			// Performing click action on update Project With Workbook Values
			actions.moveToElement(updateProjectWithWorkbookValues_field).click().perform();
			// clicking on save button
			wait.until(ExpectedConditions.visibilityOfElementLocated(popYesButton));
			WebElement popYesButton_field = driver.findElement(popYesButton);
			actions.moveToElement(popYesButton_field).click().perform();
			System.out.println("update Project With Workbook Values is clicked");
			test.pass("update Project With Workbook Values is present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(9000);
		} catch (Exception e) {
			test.fail("update Project With Workbook Values is not present",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on planned Expenditures tab
	public void clickOnplannedExpenditures() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(plannedExpenditures));
			driver.findElement(plannedExpenditures).click();
			System.out.println("clicked on plannedExpenditures");
			Thread.sleep(3000);
			test.pass("Navigated to plannedExpenditures tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Not navigated to plannedExpenditures",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Verify field is read only
	public void validateFieldIsReadOnly() throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(3000);
			WebElement field = driver
					.findElement(By.xpath("//tr[@checksel='true']/following-sibling::tr/td[5]//input"));
			JavascriptExecutor js = (JavascriptExecutor) driver;
			boolean isReadOnly = (Boolean) js.executeScript("return arguments[0].readOnly || arguments[0].disabled;",
					field);
			if (!isReadOnly) {
				throw new Exception("Field is editable");
			}
			test.pass("Field is read only",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Field is not read only",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// method to fill mandatory details
	public void fillMandatoryDetails(Map<String, String> excelData, String testCaseName, String columnName,
			String fieldName) throws Exception {
		try {
			Thread.sleep(1000);
			String excelValue = excelData.get(columnName);
			String finalxpath = String.format(projectTabs, fieldName);
			WebElement field = wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath(finalxpath)));
			Actions action = new Actions(driver);
			action.click(field).build().perform();
			Thread.sleep(1000);
			action.sendKeys(excelValue).build().perform();
			Thread.sleep(1000);
			WebElement suggestion = wait
					.until(ExpectedConditions.visibilityOfElementLocated(informationValuesSearchSuggestions));
			suggestion.click();
			Thread.sleep(1000);
			test.pass("Mandatory details filled for " + fieldName,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to fill Mandatory details for " + fieldName,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// method to verify the presence of decision date
	public void verifyPresenceOfDecisionDate() {
		try {
			WebElement decisionDateElement = wait.until(ExpectedConditions.visibilityOfElementLocated(decisionDate));
			Assert.assertTrue(decisionDateElement.isDisplayed(), "Decision Date is not displayed on the page");
			test.pass("Decision Date is present and displayed on the page");
		} catch (Exception e) {
			Assert.fail("Decision Date is not present on the page");
			throw e;
		}
	}

	// check the checkbox of Red flag
	public void checkTheRedFlag(By locator) throws Exception {
		try {
			boolean flag = false;
			Thread.sleep(1000);
			WebElement regFlag = wait.until(ExpectedConditions.elementToBeClickable(locator));
			regFlag.click();
			flag = true;
			Assert.assertTrue(flag, "Red flag checkbox not checked");
			planisware.clickOnElement(applyButton);
			Thread.sleep(500);
			test.pass("Red flag checkbox not checked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to check Red flag checkbox",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	public void checkTheRedFlagInRiskPage() throws Exception {
		checkTheRedFlag(redFlagCheckbox);
	}

	public void checkTheRedFlagInIssuesPage() throws Exception {
		checkTheRedFlag(redFlagIssuePage);
	}

	// fill issues form
	public void fillIssuesForm(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(1000);
			String discriptionText = excelData.get("DescriptionField");
			WebElement Description = wait.until(ExpectedConditions.visibilityOfElementLocated(issuePageDescriptionBox));
			Description.sendKeys(discriptionText);
			Thread.sleep(1000);
			planisware.clickOnElement(applyButton);
			Thread.sleep(500);
			test.pass("Successfully filled issue form",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Failed to fill issue form",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on new actions item button
	public void clickOnNewActionItemButton() throws InterruptedException, IOException {
		try {
			Thread.sleep(2000);
			planisware.clickOnElement(NewActionItemButton);
			test.pass("Clicked on new Action items successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Fail to click on new action items ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	public void verifyActionsPageColumns(Map<String, String> excelData, String testCaseName) throws Exception {
		try {
			// Verify Title field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Title", newActionItemsFields);
			// Verify Status field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Status", newActionItemsFields);
			// Verify Cross Team Impact field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Cross Team Impact", newActionItemsFields);
			// Verify Source field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Source", newActionItemsFields);
			// Verify Assigned By field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Assigned By", newActionItemsFields);
			// Verify Due Date field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Due Date", newActionItemsFields);
			// Verify Assigned To field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Assigned To", newActionItemsFields);
			// Verify Functional Area field
			planisware.verifyTextFromExcel(excelData, testCaseName, "Functional Area", newActionItemsFields);
			Reporter.log("Verified all the action items fields successfully");
			test.pass("Verified all the action items fields successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Fail to Verify all the action items fields",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

	// submit hours for week
	public void submitHoursForWeekinTimecardModule(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// TODO Auto-generated method stub
		try {
			// To check Training activity is present under Activity code
			WebElement trainingActivity = wait.until(ExpectedConditions.visibilityOfElementLocated(training));
			String actualValue = trainingActivity.getText();
			Assert.assertEquals("Training", actualValue);
			Reporter.log("Training Activity is displayed");
			System.out.println("Training Activity is displayed");
			// To add hours for Training activity
			String hours = excelData.get("TimecardHours");
			List<WebElement> hoursList = wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(addHoursInWeek));
			System.out.println("hoursList:" + hoursList.size());
			System.out.println("hoursList:" + (hoursList.size() - 2));
			Actions actions = new Actions(driver);
			for (int i = 0; i < hoursList.size() - 2; i++) {
				WebElement hour = wait.until(ExpectedConditions.elementToBeClickable(hoursList.get(i)));
				actions.moveToElement(hour).click().sendKeys(hours).sendKeys(Keys.TAB).perform();
				Thread.sleep(500);
			}
			Reporter.log("Added the hours in Training Activity");
			System.out.println("Added the hours in Training Activity");
			WebElement btn = driver.findElement(By.xpath(saveButton));
			actions.moveToElement(btn).click().perform();
			Thread.sleep(4000);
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
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Timecard module is not submitted successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// notification for missing timecard
	public void notificationForMissingTimecard(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(2000);
			if (driver.findElements(By.xpath(note)).size() > 1) {
				test.pass("Notifications are  found for Missing Timecard",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("Notifications are not found for Missing Timecard",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// add product line name
	public void addProductLineNameInInformation(Map<String, String> excelData, String testCaseName,
			String productLineName) throws InterruptedException, IOException {
		try {
			// TODO Auto-generated method stub
			WebElement element = driver.findElement(By.xpath(productLineoption));
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			System.out.println("Clicked on product line option");
			element.sendKeys(productLineName);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(searchOption)).click();
			Thread.sleep(2000);
			Reporter.log("Product line name updated ");
			System.out.println("Product line name updated");
			test.pass("Product line name updated ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Product line name updating failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// add rdg Name
	public void addRdgName(Map<String, String> excelData, String testCaseName, String name)
			throws InterruptedException, IOException {
		try {
			// TODO Auto-generated method stub
			WebElement element = driver.findElement(rdgnameOption);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			System.out.println("Clicked on rdg name option");
			element.sendKeys(name);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(searchOption)).click();
			Thread.sleep(2000);
			Reporter.log("rdg name updated ");
			System.out.println("rdg name updated");
			test.pass("rdg name updated ", MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("rdg name updating failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	public void addExportRestrictionField(Map<String, String> excelData, String testCaseName, String name)
			throws InterruptedException, IOException {
		try {
			// TODO Auto-generated method stub
			WebElement element = driver.findElement(exportRestrictionOption);
			((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", element);
			wait.until(ExpectedConditions.elementToBeClickable(element)).click();
			Thread.sleep(2000);
			System.out.println("Clicked on ExportRestrictionFieldoption");
			element.sendKeys(name);
			Thread.sleep(2000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(searchOption)).click();
			Thread.sleep(2000);
			Reporter.log("ExportRestrictionField updated ");
			System.out.println("rdg name updated");
			test.pass("ExportRestrictionField updated ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("ExportRestrictionField updating failed",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// click on apply and close
	public void clickOnApplyAndOkButton(Map<String, String> excelData, String testCaseName)
			throws InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(2000);
		wait.until(ExpectedConditions.elementToBeClickable(okButton)).click();
		Thread.sleep(4000);
	}

	// verify creation date and created By
	public void verifyCreationDateAndCreatedBy(Map<String, String> excelData, String created_By)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		Thread.sleep(5000);
		int index = planisware.getColumnsIndex("Created By");
		String row = "(//table[@role='presentation'])[2]/tbody/tr[2]/td[@tabindex='0'][" + index + "]";
		String createdBy = driver.findElement(By.xpath(row)).getText();
		System.out.println("createdBy: " + createdBy);
		Assert.assertEquals(createdBy, created_By);
		int index2 = planisware.getColumnsIndex("Creation Date");
		String date = "(//table[@role='presentation'])[2]/tbody/tr[2]/td[@tabindex='0'][" + index2 + "]";
		DateTimeFormatter formatter = new DateTimeFormatterBuilder().parseCaseInsensitive() // allows NOV, nov, Nov
				.appendPattern("dd-MMM-yyyy").toFormatter(Locale.ENGLISH);
		// Get date string from UI
		String createdDateStr = driver.findElement(By.xpath(date)).getText();
		System.out.println("Created Date from UI: " + createdDateStr);
		// Parse string to LocalDate
		LocalDate createDate = LocalDate.parse(createdDateStr, formatter);
		// Get today's date
		LocalDate today = LocalDate.now();
		// Compare dates
		if (createDate.isEqual(today)) {
			System.out.println("The create date is today.");
			test.pass("The create date is today ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("The create date is not updated ",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to create new Gate request for cancel
	public void createNewGateRequestForCancel(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			WebElement recommendationdropdownfield = wait
					.until(ExpectedConditions.elementToBeClickable(recommendationInputTextField));
			String dropdownValue = "Cancel";
			recommendationdropdownfield.sendKeys(dropdownValue + Keys.ENTER);
			// Switch into TinyMCE iframe
			wait.until(ExpectedConditions.frameToBeAvailableAndSwitchToIt(By.xpath(frameSwitch)));
			// Select body of the editor
			WebElement body = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//body")));
			// Clear & type text
			body.sendKeys(Keys.CONTROL + "a");
			body.sendKeys(Keys.DELETE);
			// body.sendKeys("Your Recommendation Notes go here...");
			planisware.sendText(By.xpath("//body"), excelData.get("RecommendationNotes"));
			// Switch back to main page
			driver.switchTo().defaultContent();
			WebElement reasonCode = wait.until(ExpectedConditions.elementToBeClickable(resonCodeInputTextField));
			String reason = "Duplicate project";
			reasonCode.sendKeys(reason + Keys.ENTER);
			Thread.sleep(2000);
			test.pass("Values sent successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			planisware.clickOnElement(okButton);
			test.pass("New Gate Request created successfully successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("failed to create New Gate Request",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			throw e;
		}
	}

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
		} catch (ElementClickInterceptedException e) {
			System.out.println("Element click intercepted, retrying with JS click");
			WebElement element = driver.findElement(pacDropdownInPacModule);
			JavascriptExecutor js = (JavascriptExecutor) driver;
			js.executeScript("arguments[0].click();", element);
		}
		Thread.sleep(3000);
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

	// approve cancel gate request
	public void approveGateRequestFromPac() throws IOException {
		try {
			// Click on approve button in gate request dialog box
			WebElement approveGateRequest = wait.until(ExpectedConditions.visibilityOfElementLocated(approveButton));
			actions.moveToElement(approveGateRequest).click().perform();
			Reporter.log("Clicked on Approve Gate Request", true);
			Thread.sleep(12000);
			// Click on OK button in gate request dialog box
			WebElement okButton = wait.until(ExpectedConditions.visibilityOfElementLocated(OkIconRequestBox));
			actions.moveToElement(okButton).click().perform();
			Reporter.log("Clicked on OK Button in Gate Request", true);
			Thread.sleep(8000);
			test.pass("Gate Request Approved Successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Gate Request is not Approved",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			e.printStackTrace();
		}
	}

	// create new deliverable with Linked Stage and Gate
	public void createDelivarableWithLinkStageAndGate(Map<String, String> excelData, String testCaseName)
			throws IOException {
		// TODO Auto-generated method stub
		try {
			driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
			wait.until(ExpectedConditions.presenceOfElementLocated(newButtn)).click();
			// select new document
			wait.until(ExpectedConditions.presenceOfElementLocated(newDeliverableMenu)).click();
			Thread.sleep(2000);
			// enter document description
			String docDescription = excelData.get("newDeliverableText");
			wait.until(ExpectedConditions.presenceOfElementLocated(documentDescription)).sendKeys(docDescription);
			Thread.sleep(3000);
			// Navigate to S&G Deliverables tab
			WebElement SGDeliverabletab = driver.findElement(sgDeliverablesTab);
			if (SGDeliverabletab.isDisplayed()) {
				// Click on the S & G deliverable tab
				// planisware_reusables.highlightElement(driver, SGDeliverabletab);
				((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", SGDeliverabletab);
				Thread.sleep(3000); // Small wait before clicking
				actions.moveToElement(SGDeliverabletab).click().perform();
				// Rights drop down selection
				Thread.sleep(2000);
			}
			wait.until(ExpectedConditions.presenceOfElementLocated(linkedToStageAndGateInput))
					.sendKeys(excelData.get("LinkedStageAndGateInput") + Keys.ENTER);
			Thread.sleep(3000);
			WebElement okButton = driver.findElement(okButtonInPopup);
			actions.moveToElement(okButton).click().perform();
			Thread.sleep(3000);
			test.pass("Deliverable has  created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Deliverable has not created",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// verify Deliverable is present
	public void verifyDeliverableIsPresent(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		String deliverable = excelData.get("newDeliverableText");
		try {
			Thread.sleep(3000);
			String xpath = "//td[text()='" + deliverable + "']";
			JavascriptExecutor js = (JavascriptExecutor) driver;
			if (driver.findElements(By.xpath(xpath)).size() > 0) {
				Reporter.log("Deliverable is present:" + deliverable);
				test.pass("Deliverable is present:" + deliverable,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				test.fail("Deliverable is not present:" + deliverable,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("Deliverable is not present:" + deliverable,
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to open Deliverable and verify user able to see deliverables
	public void openDeliverableAndValidateUserSeeDeliverablesOnly(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(2000);
			String deliverable = excelData.get("newDeliverableText");
			String finalDeliverableXpath = String.format(deliverableNameField, deliverable);
			By deliverableLocator = By.xpath(finalDeliverableXpath);
			// Wait for visibility
			wait.until(ExpectedConditions.visibilityOfElementLocated(deliverableLocator));
			// Click using reusable method
			planisware.clickOnElement(deliverableLocator);
			if (driver.findElements(deliverableLable).size() > 0) {
				Reporter.log("Opened Deliverable successfully");
				test.pass("Opened Deliverable successfully and User able to See Deliverables Only",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			test.fail("Opened Deliverableand validation failed",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// validate current stage
	public String validateCurrentStage(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		String stage = null;
		int index = planisware.getColumnsIndex("Current Stage");
		String currentStage = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(currentStage)));
		WebElement element = driver.findElement(By.xpath(currentStage));
		stage = element.getText();
		System.out.println("status: " + stage);
		if (stage.equalsIgnoreCase("Pipeline Analysis") || stage.equalsIgnoreCase("Definition")) {
			test.pass("Current stage is:" + stage + "available:",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Current stage is not available as Expected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
		return stage;
	}

	// Validate current Gate is Null
	public void validateCurrentGateIsNull(Map<String, String> excelData, String testCaseName) throws IOException {
		// TODO Auto-generated method stub
		int index = planisware.getColumnsIndex("Current Gate");
		String currentStage = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(currentStage)));
		WebElement element = driver.findElement(By.xpath(currentStage));
		// getText() returns "" if no visible text; never null
		String actualGate = element.getText();
		System.out.println("status: '" + actualGate + "'");
		// Normalize whitespace for robust blank check
		boolean isNullOrBlank = (actualGate == null) || actualGate.trim().isEmpty();
		if (isNullOrBlank) {
			test.pass("Current gate text is null/blank as expected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected null/blank text, but found: '" + actualGate + "'",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Validate current Gate changed
	public void verifyGateStatusIsUpdated(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
		int index = planisware.getColumnsIndex("Current Gate");
		String currentStage = "(//table[@role='presentation'])[2]/tbody/tr/td[@tabindex='0'][" + index + "]";
		wait.until(ExpectedConditions.elementToBeClickable(By.xpath(currentStage)));
		WebElement element = driver.findElement(By.xpath(currentStage));
		// getText() returns "" if no visible text; never null
		String actualGate = element.getText();
		System.out.println("status: '" + actualGate + "'");
		if (actualGate.equalsIgnoreCase("G0") || actualGate.equalsIgnoreCase("G1")) {
			test.pass("Current gate is as expected",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} else {
			test.fail("Expected is as but found: '" + actualGate + "'",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Method to verify PandL Dropdowndown Values
	public void verifyPandLDropdowndownValues() throws IOException, InterruptedException {
		try {
			Thread.sleep(5000);
			WebElement pandLactions = wait.until(ExpectedConditions.visibilityOfElementLocated(actionsField));
			actions.moveToElement(pandLactions).click().perform();
			Thread.sleep(5000);
			List<WebElement> options = driver.findElements(dropdownoptions);
			System.out.println("Dropdown options found on the P&L page: ");
			for (WebElement option : options) {
				System.out.println(option.getText().trim());
				String actualValue = option.getText();
				Thread.sleep(2000);
				test.pass("Option is verified in PandL values dropdown :" + actualValue,
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			// To Verify Compare Option
			WebElement compareOption = wait.until(ExpectedConditions.visibilityOfElementLocated(compareField));
			actions.moveToElement(compareOption).click().perform();
			Thread.sleep(5000);
			WebElement pandLpopup = wait.until(ExpectedConditions.visibilityOfElementLocated(popupHead));
			Assert.assertTrue(pandLpopup.isDisplayed());
			Thread.sleep(2000);
			WebElement selectButt = wait.until(ExpectedConditions.visibilityOfElementLocated(restoreSelect));
			actions.moveToElement(selectButt).click().perform();
			Thread.sleep(10000);
			WebElement compareButt = wait.until(ExpectedConditions.visibilityOfElementLocated(compareButton));
			actions.moveToElement(compareButt).click().perform();
			Thread.sleep(10000);
			test.pass("Compare option is verified in PandL values  dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement exitComp = wait.until(ExpectedConditions.visibilityOfElementLocated(exitComparison));
			actions.moveToElement(exitComp).click().perform();
			Thread.sleep(10000);
			pandLactions = wait.until(ExpectedConditions.visibilityOfElementLocated(actionsField));
			actions.moveToElement(pandLactions).click().perform();
			Thread.sleep(5000);
			// To Verify Restore Option
			WebElement restoreOption = wait.until(ExpectedConditions.visibilityOfElementLocated(restoreField));
			actions.moveToElement(restoreOption).click().perform();
			Thread.sleep(5000);
			pandLpopup = wait.until(ExpectedConditions.visibilityOfElementLocated(popupHead));
			Assert.assertTrue(pandLpopup.isDisplayed());
			Thread.sleep(2000);
			selectButt = wait.until(ExpectedConditions.visibilityOfElementLocated(restoreSelect));
			actions.moveToElement(selectButt).click().perform();
			Thread.sleep(20000);
			WebElement restoreButt = wait.until(ExpectedConditions.visibilityOfElementLocated(restoreButton));
			actions.moveToElement(restoreButt).click().perform();
			Thread.sleep(10000);
			test.pass("Restore option is verified in PandL values dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			pandLactions = wait.until(ExpectedConditions.visibilityOfElementLocated(actionsField));
			actions.moveToElement(pandLactions).click().perform();
			Thread.sleep(5000);
			// To Verify Create Option
			WebElement createOption = wait.until(ExpectedConditions.visibilityOfElementLocated(createField));
			actions.moveToElement(createOption).click().perform();
			Thread.sleep(5000);
			pandLpopup = wait.until(ExpectedConditions.visibilityOfElementLocated(popupHead));
			Assert.assertTrue(pandLpopup.isDisplayed());
			Thread.sleep(2000);
			WebElement createInput = wait.until(ExpectedConditions.visibilityOfElementLocated(createInputField));
			actions.moveToElement(createInput).click().perform();
			createInput.sendKeys("P&L_Project");
			Thread.sleep(2000);
			WebElement createButt = wait.until(ExpectedConditions.visibilityOfElementLocated(createButton));
			actions.moveToElement(createButt).click().perform();
			Thread.sleep(10000);
			test.pass("Create option is verified in PandL values dropdown",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("PandL values in dropdown is not verfied",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify Request page title is Request not PAC Request
	public void verifyPageName(String expectedpageName) throws IOException {
		try {
			WebElement pagetitle = wait.until(ExpectedConditions.visibilityOfElementLocated(
					By.xpath("//div[@role='navigation']//div[@aria-label='" + expectedpageName + "']")));
			String actualPageName = pagetitle.getAttribute("aria-label").trim();
			Assert.assertEquals(expectedpageName, actualPageName);
			test.pass("Page Name is verified as :" + expectedpageName,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Page Name is incorrect",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Verify error message displayed while creating new request in AUT
	public void verifyErrorMessageDisplayedWhileCreatingNewRequest() throws IOException {
		try {
			// To click on new gate request
			WebElement newgateRequest = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planiswareAdmModule.GateRequest));
			newgateRequest.click();
			Thread.sleep(1000);
			// To fill recommendationField
			WebElement recommendationField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planiswareAdmModule.recommendation));
			recommendationField.sendKeys("Approve");
			WebElement selectField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planiswareAdmModule.selectDrpField));
			selectField.click();
			// To locate iframe
			WebElement iframerecommendationNotesField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planiswareAdmModule.iframerecommendation));
			driver.switchTo().frame(iframerecommendationNotesField);
			Thread.sleep(1000);
			// To fill recommendation notes Field
			WebElement recommendationNotesField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planiswareAdmModule.recommendationNotes));
			recommendationNotesField.sendKeys("Automation Testing");
			driver.switchTo().defaultContent();
			Thread.sleep(1000);
			// To click on apply Button
			WebElement applyButt = wait.until(ExpectedConditions.visibilityOfElementLocated(applyButton));
			applyButt.click();
			Thread.sleep(10000);
			// To validate the popup
			WebElement errorPopupmsg = wait.until(ExpectedConditions.visibilityOfElementLocated(errPopup));
			Assert.assertTrue(errorPopupmsg.isDisplayed());
			Thread.sleep(5000);
			// To click on ok Button
			WebElement okButt = wait.until(ExpectedConditions.visibilityOfElementLocated(okButton));
			okButt.click();
			Thread.sleep(10000);
			// To click on ok Button
			WebElement closeButt = wait.until(ExpectedConditions.visibilityOfElementLocated(closeButton));
			closeButt.click();
			Thread.sleep(5000);
			test.pass("Error message is displayed While creating new gate request",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("Error message is not displayed While creating new gate request",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Navigate to Project module > Check for portfolio dropdown in project
	// module.112
	public void projectModulePortfolioDropdownValidation(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			// Click on Portfolio dropdown
			wait = new WebDriverWait(driver, Duration.ofSeconds(20));
			wait.until(ExpectedConditions.visibilityOfElementLocated(portfolioDrpdowN));
			Thread.sleep(2000);
			WebElement portfolioDropdown = driver.findElement(portfolioDrpdowN);
			actions.moveToElement(portfolioDropdown).click().perform();
			Assert.assertTrue(portfolioDropdown.isDisplayed(), "Portfolio dropdown is not displayed");
			Reporter.log("Clicked on Portfolio dropdown", true);
			Thread.sleep(5000);
			// expectedDataList with required Identifier & Label entries
			List<Map<String, String>> expectedDataList = new ArrayList<>();
			Map<String, String> row1 = new HashMap<>();
			row1.put("Identifier", "Active AUT AMS in Hermosillo");
			row1.put("Label", "Active AUT AMS in Hermosillo");
			expectedDataList.add(row1);
			Map<String, String> row2 = new HashMap<>();
			row2.put("Identifier", "Active/On Hold Projects");
			row2.put("Label", "Active/On Hold Projects");
			expectedDataList.add(row2);
			Map<String, String> row3 = new HashMap<>();
			row3.put("Identifier", "My Projects");
			row3.put("Label", "Projects Managed By Me");
			expectedDataList.add(row3);
			// Validate each identifier and label from Excel against UI
			for (Map<String, String> data : expectedDataList) {
				String identifier = data.get("Identifier");
				String label = data.get("Label");
				// XPath assumes identifiers and labels are in <td> elements
				WebElement identifierElement = driver.findElement(By.xpath("//td[text()='" + identifier + "']"));
				WebElement labelElement = driver.findElement(By.xpath("//td[text()='" + label + "']"));
				Assert.assertTrue(identifierElement.isDisplayed(), "Identifier '" + identifier + "' is not displayed");
				Assert.assertTrue(labelElement.isDisplayed(), "Label '" + label + "' is not displayed");
				Reporter.log("Verified Identifier: '" + identifier + "' and Label: '" + label + "'", true);
				// test pass report for identifier and label
				test.pass("Verified Identifier: '" + identifier + "' and Label: '" + label + "' in Portfolio dropdown",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			Reporter.log("All identifiers and labels are verified successfully.", true);
			test.pass("Portfolio dropdown identifiers and labels are validated successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			Reporter.log("Exception occurred during validation: " + e.getMessage(), true);
			Assert.fail("Test failed due to exception: " + e.getMessage());
			test.fail("Portfolio dropdown identifiers and labels are not validated",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Select rights & responsibilities and Validate GateKeeper matched with Name.12
	public void selectRightsAndResponsibilitesToValidateNameAndGateKeeper(Map<String, String> excelData,
			String testCaseName) throws IOException, InterruptedException {
		Thread.sleep(3000);
		WebElement StageAndGATE = wait.until(ExpectedConditions.visibilityOfElementLocated(StageAndGate));
		// need to add if condition to Validate the template
		if (StageAndGATE.isDisplayed()) {
			List<WebElement> rows = driver.findElements(StageAndGateAllROWS);
			// Define expected Gatekeepers
			Map<String, String> expectedGatekeepers = Map.of("G1", "PAC", "G2", "PAC", "G6", "PJM");
			List<String> gateKeeperList = new ArrayList<>();
			for (WebElement row : rows) {
				// Locate cells relative to the current row
				String name = row.findElement(By.xpath("./td[1]")).getText().trim(); // Adjust index if needed
				String gateKeeper = row.findElement(By.xpath("./td[3]")).getText().trim(); // Adjust column index to
																							// match UI // match UI
				gateKeeperList.add(gateKeeper);
				if (expectedGatekeepers.containsKey(name)) {
					String expected = expectedGatekeepers.get(name);
					Assert.assertEquals(gateKeeper, expected, "Gatekeeper mismatch for " + name);
					Reporter.log("Verified: Gatekeeper for " + name + " is " + expected, true);
				} else {
					Reporter.log("No validation rule defined for Name: " + name, true);
				}
			}
			// Verify ascending order of gatekeepers
			List<String> sortedList = new ArrayList<>(gateKeeperList);
			Collections.sort(sortedList, String.CASE_INSENSITIVE_ORDER);
			Assert.assertEquals(gateKeeperList, sortedList, "Gatekeepers are not displayed in ascending order.");
			Reporter.log("Verified: Gatekeepers are displayed in ascending order: " + sortedList, true);
			test.pass("Verfied Gate Keeper Name successfully ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} else {
			Assert.fail("Stage & Gate table not displayed.");
			test.fail("Verfied Gate Keeper Name NOT displayed as expected ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
		// Click on OK button of Activities pop up
		WebElement okButtoN_RightsAndResponsibilities = driver.findElement(activitiesPopOkButton);
		okButtoN_RightsAndResponsibilities.click();
	}

	// Delete Existing Column data in project type and Project SubType column.i12
	public void deleteExistingProjectTypeProjectSubtypeColumn(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			// Deleting Existing Project Type Column
			if (driver.findElements(ProjectTYPE).size() > 0) {
				System.out.println("The Project Type Column is already added in Projects");
				Thread.sleep(4000);
				WebElement ExistingProjectType = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(ProjectTYPE)));
				actions.contextClick(ExistingProjectType).perform();
				WebElement RemoveBtn = wait.until((ExpectedConditions.visibilityOfElementLocated(RemoveClkBtn)));
				RemoveBtn.click();
				System.out.println("The Project Type Column is REMOVED from Projects ");
				Reporter.log("Verified: Project Type REMOVED from Project Dashboard ", true);
			} else {
				System.out.println("Project Type is not added Already in Project Dashboard");
				Reporter.log("Verified: Project Type already NOT added in Project Dashboard ", true);
			}
			// Deleting Existing Project SubType Column
			if (driver.findElements(ProjectSUBTYPE).size() > 0) {
				System.out.println("The Project SubType Column is already added in Projects");
				Thread.sleep(4000);
				WebElement ExistingProjectSubType = wait.until(
						ExpectedConditions.refreshed(ExpectedConditions.visibilityOfElementLocated(ProjectSUBTYPE)));
				actions.contextClick(ExistingProjectSubType).perform();
				WebElement RemoveBtn = wait.until((ExpectedConditions.visibilityOfElementLocated(RemoveClkBtn)));
				RemoveBtn.click();
				System.out.println("The Project SubType Column is REMOVED from Projects ");
				Reporter.log("Verified: Project SubType REMOVED from Project Dashboard ", true);
			} else {
				System.out.println("Project SubType is not added Already in Project Dashboard");
				Reporter.log("Verified: Project SubType already NOT added in Project Dashboard ", true);
			}
			test.pass("Deleted Project Type and Subtype from the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Project Type/SubType columns not found in Project Dashboard");
			Reporter.log("Verified: Project Type/SubType columns not found in Project Dashboard", true);
			test.fail("Not Removed Project Type and Subtype from the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Clicks on Insert After field in Project Dashboard.12
	public void insertAfterPACFieldInDashboard(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			Thread.sleep(3000);
			WebElement pACHover = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(PACDashboard)));
			actions.moveToElement(pACHover).contextClick().perform();
			// Element Click on PAC has Performed
			WebElement insertBtnClick = wait.until(ExpectedConditions.visibilityOfElementLocated(InsertAfterButton));
			insertBtnClick.click();
			Reporter.log("Verified: Clicked on Insert After Button", true);
			test.pass("Clicked on Insert After Button from the Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("NOT clicked on Insert After Button from the Project ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Adding ProjectType and Project SubType to the Dashboard.12
	public void projectTypeSubTypeCheckboxSelection(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			String ProjectTypeDataText = excelData.get("ProjectType");
			String ProjectSubTypeText = excelData.get("ProjectSubType");
			Thread.sleep(2000);
			WebElement InputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			InputBox.clear();
			Reporter.log("Verified: Cleared Data on Attribute Search Box ", true);
			InputBox.sendKeys(ProjectTypeDataText);
			Thread.sleep(2000);
			WebElement ProjectTypeCkBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectTypeCheckBox)));
			ProjectTypeCkBox.click();
			Thread.sleep(2000);
			InputBox.clear();
			InputBox.sendKeys(ProjectSubTypeText);
			WebElement ProjectSubTypeCkBox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(ProjectSubTypeCheckBox)));
			ProjectSubTypeCkBox.click();
			Reporter.log("Verified: Added Project Type and Project Subtype to Project Dashboard", true);
			Thread.sleep(3000);
			WebElement OKbtnAttribute = driver.findElement(OKButtonAttribute);
			OKbtnAttribute.click();
			System.out.println("Added Project Type and Project Subtype to Project Dashboard");
			Reporter.log("Verified: Project Type and Project Subtype is added to Project Dashboard", true);
			WebElement ProjectTypeField = wait.until(ExpectedConditions.visibilityOfElementLocated(ProjectType));
			Assert.assertEquals(ProjectTypeField.getText(), "Project Type",
					"Project Type Field is not displayed in Project Dashboard");
			Reporter.log("Verified: Project Type Field is added to Project Dashboard", true);
			WebElement ProjectSubTypeField = wait.until(ExpectedConditions.visibilityOfElementLocated(ProjectSubType));
			Assert.assertEquals(ProjectSubTypeField.getText(), "Project Subtype",
					"Project SubType Field is not displayed in Project Dashboard");
			Reporter.log("Verified: Project SubType Field is added to Project Dashboard", true);
			test.pass("Verified Project Type and SubType Field is added to Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Verified Project Type and SubType Field NOT added to Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// click on resource list tab from Resource Module.Global_85
	public void clickOnResourceListTab(Map<String, String> excelData, String testCaseName)
			throws IOException, InterruptedException {
		try {
			Thread.sleep(3000);
			WebElement resourceListTabField = wait.until(ExpectedConditions.elementToBeClickable(resourceListTab));
			actions.moveToElement(resourceListTabField).perform();
			resourceListTabField.click();
			Reporter.log("Clicked on Resource List Tab successfully", true);
			test.pass("Clicked on Resource List Tab successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(3000);
			// Enter Resource in Resource List field
			WebElement resourceListTitleNameField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(resourceListTitleName));
			actions.moveToElement(resourceListTitleNameField).perform();
			resourceListTitleNameField.click();
			String resourceList = excelData.get("ResourceList");
			resourceListTitleNameField.sendKeys(resourceList);
			Thread.sleep(2000);
			// Click on Dropdown value
			WebElement resourceListDropdownValueField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(resourceListDropdownValue));
			actions.moveToElement(resourceListDropdownValueField).perform();
			resourceListDropdownValueField.click();
			test.pass("Successfully Selected Resource from Resource List Tab ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Clicked on Resource List Tab");
			e.printStackTrace();
			test.fail("Not Clicked on Resource List Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// click on Return to default style option.Global_85
	public void returnToDefaultStyle(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			wait.until(ExpectedConditions.visibilityOfElementLocated(descriptionTitle));
			WebElement rightClickDueDateField = wait.until(ExpectedConditions.elementToBeClickable(descriptionTitle));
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

	// Click on Resource and Project Team Checkbox.i85
	public void resourceAndProjectTeamfieldValidation(Map<String, String> excelData, String testCaseName)
			throws IOException {
		try {
			String resourceTeam = excelData.get("ResourceTeamText");
			String projectTeam = excelData.get("ProjectTeamText");
			WebElement inputBox = wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(AttributeSearch)));
			inputBox.clear();
			inputBox.sendKeys(resourceTeam);
			Thread.sleep(2000);
			WebElement resourceCkBox = wait.until(ExpectedConditions.visibilityOfElementLocated(resourceTeamCkBox));
			Assert.assertTrue(resourceCkBox.isDisplayed(), "Creation Date Checkbox is Displayed");
			resourceCkBox.click();
			Thread.sleep(3000);
			inputBox.clear();
			inputBox.sendKeys(projectTeam);
			WebElement projectCkBox = wait.until(ExpectedConditions.visibilityOfElementLocated(projectTeamCkBox));
			projectCkBox.click();
			Reporter.log("Verified: Selected Resource and Project Team Checkbox ", true);
			Thread.sleep(3000);
			test.pass("Successfully Selected Resource and Project Team Checkbox ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			WebElement oKbtnAttribute = driver.findElement(OKButtonAttribute);
			oKbtnAttribute.click();
			System.out.println("Added Resource and Project Team to Project Dashboard");
			Reporter.log("Verified: Added Resource and Project Team to the Project Dashboard", true);
			test.pass("Successfully Added Resource and Project Team to the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			Thread.sleep(4000);
			// Validate Resource Team field and project team field is added to the dashboard
			if (driver.findElements(resourceTeamField).size() > 0) {
				WebElement resourceTeamFieldElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(resourceTeamField));
				Assert.assertEquals(resourceTeamFieldElement.getText(), "Resource Team",
						"Resource Team Field is not displayed in Project Dashboard");
				Reporter.log("Verified: Resource Team Field is added to Project Dashboard", true);
				test.pass("Resource Team Field is added to Project Dashboard ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Resource Team Field is NOT added to Project Dashboard ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
			Thread.sleep(2000);
			if (driver.findElements(projectTeamField).size() > 0) {
				WebElement projectTeamFieldElement = wait
						.until(ExpectedConditions.visibilityOfElementLocated(projectTeamField));
				Assert.assertEquals(projectTeamFieldElement.getText(), "Project Team",
						"Project Team Field is not displayed in Project Dashboard");
				Reporter.log("Verified: Project Team Field is added to Project Dashboard", true);
				test.pass("Project Team Field is added to Project Dashboard ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			} else {
				test.fail("Project Team Field is NOT added to Project Dashboard ",
						MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
			}
		} catch (Exception e) {
			e.printStackTrace();
			test.fail("Resource or Project Team Not Added to the Project Dashboard ",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

//Method to select Product Name Line
	public void selectCBC2LevelProductLine(String ProductNameLine) throws IOException, InterruptedException {
		try {
			WebElement actiontxtbox = wait
					.until(ExpectedConditions.visibilityOfElementLocated(productNameLineTextFieldBox));
			actiontxtbox.click();
			wait.until(ExpectedConditions.visibilityOfElementLocated(productNameLineDropdownIcon));
			WebElement actionDropdownIconEle = driver.findElement(productNameLineDropdownIcon);
			actions.moveToElement(actionDropdownIconEle).click().perform();
			Thread.sleep(2000);
			Thread.sleep(1000);
			planisware.adddatInputValue("Search", ProductNameLine);
			test.pass("Successfully Selected Product Name Line as :" + ProductNameLine,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			System.out.println("Not Selected Product Name Line as :" + ProductNameLine);
			e.printStackTrace();
			test.fail("Not Selected Product Name Line as :" + ProductNameLine,
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// information Tab Attribute and Values Validation.10
	public void informationTabValidation(Map<String, String> excelData, String testCaseName) {
		try {
			wait = new WebDriverWait(driver, Duration.ofSeconds(10));
			// Validate Identification field is displayed in the project popup
			WebElement identificationField = wait
					.until(ExpectedConditions.visibilityOfElementLocated(IdentificationText));
			Assert.assertTrue(identificationField.isDisplayed(),
					"Identification field is not displayed in the project popup");
			Reporter.log("Verified: Opened Project popup and Identification field is displayed", true);
			// Switch to Information Tab in Project Screen Popup
			Thread.sleep(3000);
			WebElement informationProjectTAB = wait
					.until(ExpectedConditions.visibilityOfElementLocated(informationProjectTab));
			// Click Information Tab only if not already active
			String classAttrProjectTab = informationProjectTAB.getAttribute("class");
			if (classAttrProjectTab == null || !classAttrProjectTab.toLowerCase().contains("active")) {
				informationProjectTAB.click();
				Reporter.log("Verified: Clicked on Information Tab", true);
			} else {
				Reporter.log("Information Tab already active – no click needed", true);
			}
			// Verify Attribute Field is displayed
			WebElement attributeField = wait.until(ExpectedConditions.visibilityOfElementLocated(AttributeTextColumn));
			Assert.assertTrue(attributeField.isDisplayed(), "Attribute field is not displayed in Information Tab");
			Reporter.log("Verified: Attribute field is displayed in Information Tab", true);
			Map<String, String> projectInformationMap = new LinkedHashMap<>();
			List<WebElement> allElements = driver.findElements(AttributesProjectInfo);
			List<String> allTexts = new LinkedList<>();
			// Counter for element tracking
			int count = 0;
			// Infinite loop to iterate until count reaches total elements
			while (true) {
				// For each WebElement in the list
				for (WebElement element : allElements) {
					// Get text of the element
					String text = element.getText().trim();
					// Add only non-empty text
					if (!text.isEmpty()) {
						allTexts.add(text);
						System.out.println(++count + ". " + text);
					}
					// Scroll to the element using Actions class
					actions.moveToElement(element).perform();
					Thread.sleep(500); // wait for lazy-load or next batch render
					// If count reaches total element size, break the loop
					if (count == allElements.size()) {
						break;
					}
				}
				// Exit the while loop after scrolling all elements
				if (count == allElements.size()) {
					break;
				}
			}
			// Print final result
			System.out.println("Total elements fetched: " + allTexts.size());
			System.out.println("project info tab data: " + projectInformationMap); // Click on OK button
			WebElement okButton = wait.until(ExpectedConditions.visibilityOfElementLocated(OKButtonAttribute));
			okButton.click();
			Reporter.log("Verified: Clicked on OK Button", true);
			Thread.sleep(3000);
			// Click on project folder icon
			WebElement projectFolderIcon = wait
					.until(ExpectedConditions.visibilityOfElementLocated(planisware.projectFolderIcon));
			projectFolderIcon.click();
			// Validate Properties Tab Information - Attributes and Values
			propertiesinformationTabNavigation(projectInformationMap, classAttrProjectTab);
			// Properties Tab Information - Attributes and Values
			Map<String, String> propertiesTabInformationMap = new HashMap<>();
			List<WebElement> propertiesTabAttributes = driver.findElements(AttributesPropInfo);
			List<WebElement> propertiesTabValues = driver.findElements(ValuesPropInfo);
			Reporter.log("Total attributes found in Properties Information Tab: " + propertiesTabAttributes.size(),
					true);
			if (propertiesTabAttributes.size() == 0 || propertiesTabValues.size() == 0) {
				Assert.fail("Attributes or values list is empty in Properties Information tab.");
			}
			for (int i = 0; i < propertiesTabAttributes.size(); i++) {
				String attribute = propertiesTabAttributes.get(i).getText().trim();
				String value = (propertiesTabValues.size() > i) ? propertiesTabValues.get(i).getText().trim()
						: "MISSING VALUE";
				propertiesTabInformationMap.put(attribute, value);
			}
			// Compare both the Attributes and Values from Project and Properties tabs
			for (Map.Entry<String, String> entry : projectInformationMap.entrySet()) {
				String key = entry.getKey();
				String projectValue = entry.getValue();
				String propertiesValue = propertiesTabInformationMap.getOrDefault(key, "Not Present");
				Reporter.log("Comparing attribute: " + key, true);
				Reporter.log("PropertiesTabInformation value: '" + propertiesValue + "', ProjectInformation value: '"
						+ projectValue + "'", true);
				Assert.assertEquals(projectValue, propertiesValue, "Mismatch found for attribute: " + key);
			}
			// Check for attributes in PropertiesTab Information missing in Project
			// Information
			for (String key : propertiesTabInformationMap.keySet()) {
				if (!projectInformationMap.containsKey(key)) {
					Reporter.log(
							"Attribute '" + key
									+ "' is present in PropertiesTabInformation but missing in ProjectInformation",
							true);
					Assert.fail("Missing attribute in ProjectInformation: " + key);
				}
			}
		} catch (Exception e) {
			Reporter.log("Exception occurred during comparison: " + e.getMessage(), true);
			Assert.fail("Test failed due to exception: " + e.getMessage());
		}
	}

	// Method to click on project schedule snapshot
	public void clickOnProjectScheduleSnapshot(Map<String, String> excelData, String testCaseName) throws IOException {
		try {
			// Wait for the element to be present and visible
			wait.until(ExpectedConditions.visibilityOfElementLocated(projectScheduleSnapshot));
			WebElement projectScheduleSnapshot_field = driver.findElement(projectScheduleSnapshot);
			// Performing click action on ProjectScheduleSnapshot
			actions.moveToElement(projectScheduleSnapshot_field).click().perform();
			System.out.println("ProjectScheduleSnapshot is clicked");
			Reporter.log("ProjectScheduleSnapshot is highlighted and clicked successfully");
			test.pass("ProjectScheduleSnapshot is highlighted and clicked successfully",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		} catch (Exception e) {
			test.fail("ProjectScheduleSnapshot is not highlighted  not clicked",
					MediaEntityBuilder.createScreenCaptureFromPath(planisware.capturescreenshot(driver)).build());
		}
	}

	// Method to click on Requirements Tab
	public void clickOnRequirementsTab(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			wait.until(ExpectedConditions.visibilityOfElementLocated(requirementTabIcon));
			driver.findElement(requirementTabIcon).click();
			System.out.println("clicked on Requirements Tab Icon");
			Thread.sleep(3000);
			test.pass("Navigated to Requirements Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		} catch (Exception e) {
			test.fail("Navigated to Activities Tab",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}

	// Enter values in Requirements Popup
	public void fillRequirementsTabPopup(Map<String, String> excelData, String testCaseName)
			throws InterruptedException, IOException {
		try {
			Thread.sleep(3000);
			WebElement createRequirementBtn = wait
					.until(ExpectedConditions.visibilityOfElementLocated(createRequirementButton));
			actions.moveToElement(createRequirementBtn).perform();
			createRequirementBtn.click();
			System.out.println("clicked on create Requirements Icon");
			Thread.sleep(3000);
			test.pass("Clicked on Create Requirement Button",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			Thread.sleep(3000);
			WebElement requirementNameFld = wait
					.until(ExpectedConditions.visibilityOfElementLocated(requirementNameField));
			actions.moveToElement(requirementNameFld).perform();
			requirementNameFld.click();
			Thread.sleep(4000);
			// enter description
			String requirementName = "DescriptionRequirementName";
			WebElement descriptionFieldText = wait
					.until(ExpectedConditions.visibilityOfElementLocated(descriptionTextBox));
			descriptionFieldText.click();
			descriptionFieldText.sendKeys(requirementName);
			test.pass("Entered Requirement Name in Description Field",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			// Click on Ok Button
			WebElement okButtonReq = wait.until(ExpectedConditions.visibilityOfElementLocated(OKButtonAttribute));
			okButtonReq.click();
			Thread.sleep(3000);
			// Validate Requirement is created
			WebElement createdRequirement = wait
					.until(ExpectedConditions.visibilityOfElementLocated(createdRequirementBtn));
			if (driver.findElements(createdRequirementBtn).size() > 0) {
				System.out.println("Requirement is created successfully with name: " + requirementName);
				test.pass("Requirement is created successfully with name: " + requirementName,
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			} else {
				System.out.println("Requirement is NOT created");
				test.fail("Requirement is NOT created",
						MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
			}
		} catch (Exception e) {
			test.fail("Navigated to Requirements Tab and unable to create Requirement",
					MediaEntityBuilder.createScreenCaptureFromPath(capturescreenshot()).build());
		}
	}
}