package test;

import java.io.FileInputStream;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Properties;
import org.testng.Assert;
import org.testng.ITestResult;
import org.testng.annotations.AfterMethod;
import org.testng.annotations.BeforeClass;
import org.testng.annotations.BeforeMethod;
import org.testng.annotations.Test;
import page.planisware_ADM_reusables;
import page.planisware_AUT_reusables;
import page.planisware_ExcelUtil;
import page.planisware_Global_reusables;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;

/* Pre-requisites for Global BU Regression Test Cases:
 * All the Test user accounts should be configured with AUT BU using Postman tool.
 * Environment and Execution mode should be updated in Setup.properties File
 */
public class PLANISWARE_Global_BU extends planisware_setUpEnvironment {
	planisware_ExcelUtil excel = new planisware_ExcelUtil();
	public planisware_AUT_reusables planiswareAutModule;
	public planisware_reusables planisware;
	public planisware_Global_reusables planiswareGlobalModule;
	public planisware_ADM_reusables planiswareAdmModule;
	Properties properties = new Properties();

	@BeforeClass
	public void loadProperties() throws Exception {
		prop = new Properties();
		FileInputStream setip = new FileInputStream(
				System.getProperty("user.dir") + "//src//test//resources//Setup.properties");
		prop.load(setip);
		System.out.println("Properties loaded successfully...");
	}

	@Override
	@BeforeMethod
	public void setUp() {
		super.setUp();
	}

	/*
	 * In Project go to Rights and Responsibilities tab and navigate to group with
	 * Right permission field and check current role have edit access.
	 */
	@Test
	public void TC82_Global_ProjectModule_verifyCurrentRoleHaveEditAccess() throws Exception {
		String testCaseName = "TC82_Global_ProjectModule_verifyCurrentRoleHaveEditAccess";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("currentRole" + excelData.get("Role"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Clicking on Project home page
				// planisware.clickOnProjectModule();
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project Number.
				planisware.projectNameSelection();
				// Clicking on Rights and Responsibilities tab.
				planisware.selectTabsFromProjectPopup("Rights & Responsibilities");
				// Clicking on User Group with Write Permission.
				planiswareGlobalModule.clickOnUserGroupWithWritePermission(excelData, testCaseName);
				// Verifying current role have edit access.
				planiswareGlobalModule.verifyCurrentRoleHaveEditAccess(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project module, validate insert after name field in dashboard.
	@Test
	public void TC65_Global_ProjectModule_InsertAfterNameFieldInDashboard() throws Exception {
		String testCaseName = "TC65_Global_ProjectModule_InsertAfterNameFieldInDashboard";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// creating project of type 1
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Insert after name field in dashboard.
				planiswareGlobalModule.InsertAfterNameFieldInDashboard(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * After launching the URL, navigate to the Project icon. From the list of
	 * available projects, select one project. Then go to the Overdue Deliverables
	 * section and verify the existing values displayed.
	 */
	public void TC21_PLW_Global_Project_OverdueDeliverables() throws Exception {
		String testCaseName = "TC21_PLW_Global_Project_OverdueDeliverables";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC21_PLW_Global_Project_OverdueDeliverables");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			// Story:403
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the stage and Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Switch to Deliverables tab
				String Tab2 = excelData.get("TabName");
				planisware.switchToTab(excelData, testCaseName, Tab2);
				// Create Overdue Deliverables
				planiswareGlobalModule.createNewDeliverable(excelData, testCaseName);
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating to the Overdue Deliverables
				planiswareGlobalModule.clickOnOverdueDeliverables();
				// Verifying all the fields in the Overdue Deliverables page
				planiswareGlobalModule.verifyOverdueDeliverables(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Go to
	 * the Action Items section. Create a new Action Item.
	 */
	public void TC22_PLW_Global_Project_CreatingActionItems() throws Exception {
		String testCaseName = "TC22_PLW_Global_Project_CreatingActionItems";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating to the action items
				planiswareGlobalModule.clickOnActionItems();
				// Creating new Action items
				planiswareGlobalModule.createNewActionItems(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Add the
	 * Landing zone page. Create part numbers
	 */
	public void TC39_PLW_Global_Project__LandingZone_CreatePartNumberAndVerify() throws Exception {
		String testCaseName = "TC39_PLW_Global_Project__LandingZone_CreatePartNumberAndVerify";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC39_PLW_Global_Project__LandingZone_CreatePartNumberAndVerify");
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			// Story 362
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Adding the Landing page
				planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
				// Clicking on the part number Button and create new part number
				planiswareGlobalModule.clickOnManagePartNumberButtonAndCreatePartNumber(excelData, testCaseName);
				// Clicking on the part number dropdown and select value
				planiswareGlobalModule.choosePartNumberForInput(excelData, testCaseName);
				// Clicking on the part number1 dropdown and select value
				planiswareGlobalModule.choosePartNumber1ForInput(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Verify PDF is downloadable
				planiswareGlobalModule.verifyNewRequestPptIsGettingDownloaded(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Import P&L and update the workbook, Planned expenditure should show the data.
	@Test
	public void TC28_Global_ProjectModule_UpdateWorkbook() throws Exception {
		String testCaseName = "TC28_Global_ProjectModule_UpdateWorkbook";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Verify Planned expenditure is blank
				planisware.verifyPlannedExpendituresIsNotPresent();
				// Navigate to P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Global28"),
						properties.getProperty("GlobaleP_L"));
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				planisware.verifyPlannedExpenditures();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Global-61 To submit and remove hours in Timecard Module
	 */
	@Test
	public void TC61_Global_TovalidateTimecard() throws Exception {
		String testCaseName = "TC61_Global_TovalidateTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Navigating to the Home page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// To click on Timecard Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To submit hours in Timecard Module
				planisware.submitHoursinTimecardModule(excelData, testCaseName);
				// To remove hours in Timecard Module
				planisware.removehoursinTimecardModule(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Global-60 Navigate to Time Card Module Navigate to Time card input set up the
	 * date range as past date Verify the time card view should be disable
	 */
	@Test
	public void TC60_Global_ToverifypastDateviewinTimecard() throws Exception {
		String testCaseName = "TC60_Global_ToverifypastDateviewinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Navigating to the Home page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// To click on Timecard Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify past date in Timecard
				planisware.verifypastDateinTimecard(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validate whether user able to add creation date for existing project
	@Test
	public void TC08_PLW_Global_Project_CreationDateCheck() throws Exception {
		planisware = new planisware_reusables(test);
		String testCaseName = "TC08_PLW_Global_Project_CreationDateCheck";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("Creation date validation");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				// planiswareGlobalModule.findExistingPolicyCreationDate(excelData,
				// testCaseName);
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Delete Existing Column data in project column
				planiswareGlobalModule.deleteExistingColumnData(excelData, testCaseName);
				// Clicks on Insert After field in Project Dashboard
				planiswareGlobalModule.insertAfterNameFieldInDashboard(excelData, testCaseName);
				// Click on Creation Date Checkbox
				planiswareGlobalModule.creationDateCheckboxSelection(excelData, testCaseName);
				// Verify Project Creation Date
				planiswareGlobalModule.projectCreationDateCheck(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validate Fields from Tile Overview Page
	@Test
	public void TC09_PLW_Global_Project__TileOverview_Fields() throws Exception {
		String testCaseName = "TC09_PLW_Global_Project__TileOverview_Fields";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC09_Global_Project project number Tile Overview validation");
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// BU ADMIN, FADM, PJM, PMO, PROG, SUPPORT, TEAM MEMBER
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Validating for BU Admin & Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Validate Fields from Tile Overview Page
				planiswareGlobalModule.clickTileOverView(excelData, testCaseName);
				// Validate fields in Tile Overview Page
				planiswareGlobalModule.validateOnTileOverViewElements(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project module > project > Information tab > Verify for all attributes.
	@Test
	public void TC11_PLW_Global_Project_GateApprovers() throws Exception {
		String testCaseName = "TC11_PLW_Global_Project_GateApprovers";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		String pAC_ApproversName = excelData.get("PACapprovers");
		String pMO_Approvers = excelData.get("PMOapprovers");
		String bU_ADMIN = excelData.get("BUadmins");
		System.out.println("TC11_Global_Project " + " Gate Approvers Validation" + " The Expected PAC_Approvers are "
				+ pAC_ApproversName + " The Expected PMO_Approvers are " + pMO_Approvers
				+ " The Expected BU Admins are " + bU_ADMIN);
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("PACTEUsername"), prop.getProperty("PACTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("SponserTEUsername"), prop.getProperty("SponserTEID"));
		rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMemberTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Properties(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("Gate Approvers");
				// Click on Gate Approvers tab
				planiswareGlobalModule.gateApproversPAC(excelData, testCaseName);
				// Navigate to Project Dashboard
				planiswareGlobalModule.navigateToProjectDashboard(excelData, testCaseName);
				// Select project Number from dashboard
				planisware.projectNameSelection();
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("Gate Approvers");
				// Click on Gate Approvers tab
				planiswareGlobalModule.gateApproversPAC(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project module > project > Resources tab > Verify it should show the
	// resource list and the new resource list should be based on BU only.
	@Test
	public void TC15_PLW_Global_Project_NewGenericResources() throws Exception {
		String testCaseName = "TC15_PLW_Global_Project_NewGenericResources";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC15_Global_Project Resource validation");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Select project Number from dashboard
				planisware.projectNameSelection();
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("Resources");
				// Validate Documents Folder Structure
				planiswareAdmModule.validate_Resource_Properties_Tab(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Project Baseline Page Validation.97
	@Test
	public void TC97_PLW_Global_Project_ProjectBaselinePage_Validation() throws Exception {
		String testCaseName = "TC97_PLW_Global_Project_ProjectBaselinePage_Validation";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC97_Global_Project Project Baseline Page Validation");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// Validate Business Justification field value
				planiswareGlobalModule.projectBaselinePageValidation(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Information Tab Business Justification field value.110
	@Test
	public void TC110_PLW_Global_Project_Businessjustification_ValueTextValidation() throws Exception {
		String testCaseName = "TC110_PLW_Global_Project_Businessjustification_ValueTextValidation";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println(
				"TC110_Global_Project Validating Page and Information Tab Business Justification value field Validation");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Click on Information tab from Project Properties page
				planiswareGlobalModule.propertiesinformationTabNavigation(excelData, testCaseName);
				// Validate Business Justification field value
				planiswareGlobalModule.informationTabBusinessJustificationFieldValue(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Project > Stage & Gate page
	@Test
	public void TC115_PLW_Global_Project_IdentificationDropdown() throws Exception {
		String testCaseName = "TC115_PLW_Global_Project_IdentificationDropdown";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC115_Global_Project Stage & Gate page Validation ");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Create New Deliverable
				planiswareGlobalModule.deliverablesCreateNewDeliverableValidateIdentificationDropdown(excelData,
						testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Verified: Project Manager Name is already available in Project Dashboard,
	// Project Home Page, Action Items, Decisions, Issues, Risk Tab
	@Test
	public void TC117_PLW_Global_Project__DataTab_FieldValidation() throws Exception {
		String testCaseName = "TC117_PLW_Global_Project__DataTab_FieldValidation";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println(
				"TC117_Global_Project Project Homepage , Action Items, Decisions, Issues, Risk, Tab Validation");
		String nameOfDecisionOwner = excelData.get("DecisionOwnerName");
		System.out.println("Decision Owner Name to be added: " + nameOfDecisionOwner);
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Properties(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Validate and add Action Item - Project Manager Name
				planiswareGlobalModule.actionItemProjectManagerName(excelData, testCaseName);
				// Validate and add Decision - Decision Owner Name
				planiswareGlobalModule.decisionTabDecisionOwnerName(excelData, testCaseName);
				// Validate and add Issue - Issue Owner Name
				planiswareGlobalModule.issuesTabIssueOwnerName(excelData, testCaseName);
				// Validate and add Risk - Risk Owner Name
				planiswareGlobalModule.risksTabRiskOwnerName(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Create a
	 * gate request and it should throw an error
	 */
	public void TC37_PLW_Global_Project__verifyGateRequestError() throws Exception {
		String testCaseName = "TC37_PLW_Global_Project__verifyGateRequestError";
		//
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Verify error message while creating Gate Request
				planiswareGlobalModule.verifyErrorPopup();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * In Portfolio module, click on Overdue Items Escalations report and verify the
	 * fields present in Overdue items escaltion
	 */
	@Test
	public void TC50_Global_PortfolioModule_VerifyingFields() throws Exception {
		String testCaseName = "TC50_Global_PortfolioModule_OverdueItemsEscalations_VerifyingFields";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("option" + excelData.get("SelectField"));
		System.out.println("nametextdata" + excelData.get("nametextdata"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #AUT SPRINT 2- STORY 30validating for PJM, PMO, Resouce/Project Manager,
			// Support TE
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Creating action items
				planisware.createActionItem(entry.getValue(), testCaseName);
				// creating risk
				planisware.createRiskForIssueCreation(excelData, testCaseName);
				// creating issue
				planisware.createIssueForProject(excelData, testCaseName);
				// Clicking on Portfolio Reporting module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Clicking on Configured Reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				/*
				 * Clicking on Overdue Items Escalations and validating Issues, Risks, Actions
				 * items and Deliverables options.
				 */
				planiswareGlobalModule.clickOnoverdueItemsEscalations(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Portfolio module,verify the actual hours info is shown.
	// Validating using Resouce/Project Manager role
	@Test
	public void TC53_Global_PorfolioModule_ActualHoursTimeCard() throws Exception {
		String testCaseName = "TC53_Global_PorfolioModule_ActualHoursTimeCard";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on self service dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// click on Actual Hours Time Card
				planiswareGlobalModule.clickOnActualHoursTimeCard(excelData, testCaseName);
				// validate actual hours
				planiswareGlobalModule.verifyActualHours(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Portfolio module,verify  the Time Card input hours info is shown.
	// Validating using Resouce/Project Manager role
	@Test
	public void TC54_Global_PorfolioModule_TimeCardInputHours() throws Exception {
		String testCaseName = "TC54_Global_PorfolioModule_TimeCardInputHours";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on self service dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// click on Actual Hours Time Card
				planiswareGlobalModule.clickOnTimecardInputHours(excelData, testCaseName);
				// validate actual hours
				planiswareGlobalModule.verifyInputHours(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Checking different filter present in action item in Portfolio module.
	// Validating using Resouce/Project Manager role
	@Test
	public void TC55_Global_PorfolioModule_CheckForFilters() throws Exception {
		String testCaseName = "TC55_Global_PorfolioModule_CheckForFilters";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> filterData = new LinkedHashMap<>();
		filterData.put("Gate", "G0");
		filterData.put("PAC", "TS EMEA");
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// Selecting portfolio module
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on self service dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// click on Actual Hours Time Card
				planiswareGlobalModule.clickOnActionItemsInSelfService(excelData, testCaseName);
				// apply different filters one by one and validate
				for (Map.Entry<String, String> entryField : filterData.entrySet()) {
					String field = entryField.getKey();
					String input = entryField.getValue();
					planiswareGlobalModule.checkFilterData(field, input);
					planiswareGlobalModule.verifyFilterDataDisplayed(field);
				}
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC98_PLW_Global_Project_InformationTab_RevisedPPAPPlanDate() throws Exception {
		String testCaseName = "TC98_PLW_Global_Project_InformationTab_RevisedPPAPPlanDate";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC98_PLW_Global_Project InformationTab RevisedPPAPPlanDate ");
		String nameOfDecisionOwner = excelData.get("DecisionOwnerName");
		System.out.println("Decision Owner Name to be added: " + nameOfDecisionOwner);
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planiswareGlobalModule = new planisware_Global_reusables(test);
				planisware = new planisware_reusables(test);
				// Navigate to Home Page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Select project Number from dashboard
				planisware.projectNameSelection();
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("Information");
				// Validate Revised PPAP Plan Date field is displayed and value field is
				// disabled
				planiswareGlobalModule.informationTabRevisedPPAPPlanDateField("Revised Plan G5 Date", "");
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Properties(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Click on Information tab from Project Properties page
				planiswareGlobalModule.propertiesinformationTabNavigation(excelData, testCaseName);
				// Validate and add Action Item - Project Manager Name
				planiswareGlobalModule.propertiesInformationTabRevisedPPAPPlanDateField("Revised Plan G5 Date", "");
				// planiswareGlobalModule.validate Stage and Gate Tab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// Validate Revised PPAP Plan Date field is displayed and value field is
				// disabled
				planiswareGlobalModule.pPAPprojectBaselinePageValidation(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validate External Links on an existing project
	@Test
	public void TC13_PLW_Global_Project_Enterlinks_Pages() throws Exception {
		String testCaseName = "TC13_PLW_Global_Project_Enterlinks_Pages";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC13_Global_Project External Links validation");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		try {
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planiswareGlobalModule = new planisware_Global_reusables(test);
				planisware = new planisware_reusables(test);
				// Navigate to Home Page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Select project Number from dashboard
				planisware.projectNameSelection();
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("External Links");
				// Click on External Links
				planiswareGlobalModule.clickOnExternalLinks(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// verify all projects based on portfolio
	@Test
	public void TC02_HomeModule_verifyAllProjectBasedOnPortfolio() throws Exception {
		String testCaseName = "TC02_HomeModule_verifyAllProjectBasedOnPortfolio";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.clickOnPortfolioDropdown();
				// select portfolio type
				planisware.selectPortfolioType(properties.getProperty("Active/OnHoldProjects"));
				// validate table data
				planiswareGlobalModule.ValidateDataForActiveAndHoldPortfolioTypesOnProjectPage();
				// click on portfolio dropdown
				planisware.clickOnPortfolioDropdown();
				// select portfolio type
				planisware.selectPortfolioType(properties.getProperty("MyProjects"));
				// validate table data
				planiswareGlobalModule.ValidateDataForMyProjects(prop.getProperty("ProjectManagerTEID"));
				// clear filter
				planiswareGlobalModule.clearFilter();
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Verify action item for pac approver
	@Test
	public void TC100_Global_ProjectModule_verifyActionItemForPacApprover() throws Exception {
		String testCaseName = "TC100_Global_ProjectModule_verifyActionItemForPacApprover";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(excelData);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());// login as PMO
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// create project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to action Item
				planisware.navigateToActionItem(excelData, testCaseName);
				planisware.createActionItemWithoutAssignedBy(prop.getProperty("PMOTEID"), testCaseName);
				planisware.navigateToHomeModule();
				// Select My Actions page
				planisware.selectPageSelection(excelData, testCaseName, "My Actions");
				planisware.addColumnsInTable("Identifier", "Title");
				// verify My Action Item
				planisware.verifyActionItemIsNotPresent(excelData, testCaseName);
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.openActionItem(testCaseName);
				planisware.selectAssignedTo("TE610102", testCaseName);
				planisware.navigateToHomeModule();
				// Select My Actions page
				planisware.selectPageSelection(excelData, testCaseName, "My Actions");
				// verify My Action Item
				planisware.verifyActionItemIsPresent(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// My deliverables and Documents should visible based on the portfolio types.
	@Test
	public void TC06_Global_HomeModule_ValidateMydeliverablesAndDocBasedOnportifolioTypes() throws Exception {
		String testCaseName = "TC06_Global_HomeModule_ValidateMydeliverablesAndDocBasedOnportifolioTypes";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(excelData);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Documents");
				// Create Deliverable
				String deliverableNumber = planisware.createDelivarableForProject(entry.getValue());
				// Create Document
				String docNumber = planisware.createDocumentForProject();
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "My deliverables");
				// click on dropdown
				planisware.clickOnPortfolioDropdown();
				// select portfolio type
				planisware.selectPortfolioType(properties.getProperty("MyProjects"));
				// validate table data
				planiswareGlobalModule.ValidateDataForPortfolioTypes(entry.getValue());
				// verify Documents should visible based on the project type.
				planisware.selectPageSelection(excelData, testCaseName, "Documents");
				// select project from dropdown
				planisware.selectProjectFromDropdown(excelData);
				planisware.verifyDocumentIsPresent(docNumber);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Verify Hours And Expenditure start date after change in upload P and L,
	@Test
	public void TC109_Global_ProjectModule_UpdateWorkbook() throws Exception {
		String testCaseName = "TC109_Global_ProjectModule_UpdateWorkbook";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Globa109"),
						properties.getProperty("GlobalP_L1"));
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				planisware.navigateToHoursAndExpenditure();
				planisware.filterColumnInTable("PNL", "Type");
				Map<String, String> map1 = planisware.checkStartDateAndEndDate(excelData, testCaseName);
				// Navigate to P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Globa109"),
						properties.getProperty("GlobalP_L2"));
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				planisware.navigateToHoursAndExpenditure();
				planisware.filterColumnInTable("PNL", "Type");
				Map<String, String> map2 = planisware.checkStartDateAndEndDate(excelData, testCaseName);
				planisware.validateNoYearsInPast(map1, map2);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Verify created risks should be Shown on home module Risk Page
	// STORY 34.1 Issue Generation from Risk.
	// STORY 47 - Notify PMO/PJM if Deadline on Risk is in the past or red flag
	@Test
	public void TC03_Global_HomeModule_Createrisk() throws Exception {
		String testCaseName = "TC03_Global_HomeModule_Createrisk";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		// log in by PJM,PMO,Admin,BU Admin,TEIS PAC Approver,Support
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				planisware.createRisk(excelData, testCaseName, entry.getValue());
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "Risks");// switch to risk page
				planisware.verifyRiskPageData(excelData, testCaseName);
				// select project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				planisware.navigateToRisksItem(excelData, testCaseName);
				planisware.OpenRiskFromList(excelData, testCaseName); // open created Risk
				planisware.createIssueFromRisk();// create issue
				planisware.navigateToIssueTab();
				// validate Issue
				planisware.verifyIssueIsPresent(excelData, testCaseName);
				planisware.OpenIssueFromList(); // open created Risk
				planisware.navigateToDocumentsAndCreateDocument(excelData, testCaseName);
				planisware.ClickOnIssuePopOk();
				// create Red flag risk
				planisware.createRedFlagRisk(excelData, testCaseName, entry.getValue());
				// Navigate to home model
				planisware.navigateToHomeModule();
				// Navigate to WorkBoxPage
				planisware.selectPageSelection(excelData, testCaseName, "Workbox");
				// Verify notification created
				planisware.notificationOfRedFlag(excelData, testCaseName);
				planisware.verifyRiskPageData(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			// Login as PAC Approver/RM/Finance/Sponsor/Team Members/Essential Team Member
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
			rolesID.put(prop.getProperty("SponserTEUsername"), prop.getProperty("SponserTEID"));
			rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMember"));
			for (Map.Entry<String, String> entry : rolesID2.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.verifyProjectModuleIsNotPresent(excelData, testCaseName, "Projects");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Project > Properties page > Information tab > Verify all field should have
	// field description.
	@Test
	public void TC114_PLW_Global_Project_PropertiesInformationTab() throws Exception {
		String testCaseName = "TC114_PLW_Global_Project_PropertiesInformationTab";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC114_Global_Project Information Tab Validation");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware = new planisware_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Navigate to Home Page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planiswareGlobalModule.validate Properties(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Click on Information tab from Project Properties page
				planiswareGlobalModule.propertiesinformationTabNavigation(excelData, testCaseName);
				// Validate Description on Information tab from Project Properties page
				planiswareGlobalModule.propertiesinformationTabDescription(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * In Project module, click on Properties information tab and verify gates
	 * count.
	 */
	@Test
	public void TC106_Global_ProjectModule_verifyGatesCountOnInformationTab() throws Exception {
		String testCaseName = "TC106_Global_ProjectModule_verifyGatesCountOnInformationTab";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #BU Deployment- REQ 71 validating for PMO role
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Clicking on Project home page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Stage & Gate tab icon.
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Validating Stage and Gate tab values.
				planiswareGlobalModule.validateNumberOfGates(excelData, testCaseName);
				// Clicking on Properties tab icon.
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Information tab.
				planisware.clickOnInformation(excelData, testCaseName);
				// Validating gates count on Information tab.
				planiswareGlobalModule.verifyGatesCountOnInformationTab(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * In Project module, validate Gate Keeper value with date in Deliverables tab
	 * under Stage & Gate page.
	 */
	@Test
	public void TC111_Global_ProjectModule_ValidateGateKeeperValueWithDate() throws Exception {
		String testCaseName = "TC111_Global_ProjectModule_ValidateGateKeeperValueWithDate";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #BU Deployment Story 36 validating for PJM role
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// clicking on project folder
				// planisware.clickOnProjectModule();
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for ADM project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Stage & Gate tab icon.
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Navigate to Deliverables tab and validate Gate Keeper with date
				planiswareGlobalModule.validateGateKeeperWithDate(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Portfolio module,validate Planned Versus Actual Hours grouped by Role.
	// No story is mentioned, Validating using Enhanced
	@Test
	public void TC52_Global_PorfolioModule_validatePlannedVersusActualHoursGroupedByRole() throws Exception {
		String testCaseName = "TC52_Global_PorfolioModule_validatePlannedVersusActualHoursGroupedByRole";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Clicking on Configured Reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// Clicking on Planned Versus Actual Hours.
				planisware.validatePlannedVersusActualHours(excelData, testCaseName);
				// Validating Planned Versus Actual Hours grouped by Role.
				planiswareGlobalModule.validatePlannedVersusActualHoursGroupedByRole(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Configure default module as per role
	// AUT SPRINT 2- STORY 68 - Validating for Resource/Project Manager, Project
	// Manager, PMO, BU Admin, Enhanced Team Member roles
	@Test
	public void TC103_Global_HomeModule_CheckPages() throws Exception {
		String testCaseName = "TC103_Global_HomeModule_CheckPages";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMemberTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Validating pages are avilable as per role
				planiswareGlobalModule.validatePages("Workbox", "Issues", "Risks");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * In Project module, click on Properties information tab and verify Platform
	 * Product. # AUT SPRINT 1- STORY 7, STORY 4 validating for PMO and Enhanced
	 * Team Member role.
	 */
	@Test
	public void TC51_Global_ProjectModule_verifyPlatformProduct() throws Exception {
		String testCaseName = "TC51_Global_ProjectModule_verifyPlatformProduct";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMemberTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project number Icon.
				planisware.projectNameSelection();
				// Clicking on Information tab.
				planiswareAutModule.clickOninformationTab(excelData, testCaseName);
				// Validating Platform Product.
				planiswareGlobalModule.enterPlatformProduct(excelData, testCaseName);
				// Inserting Platform Product
				planiswareGlobalModule.InsertAfterNameFieldInDashboard("Platform Name");
				// Validating Column Value
				planiswareGlobalModule.checkColumnInsertedInDashboard("Platform Name");
				// Inserting Platform Product
				planiswareGlobalModule.InsertAfterNameFieldInDashboard("Platform Product");
				// Validating Column Value
				planiswareGlobalModule.checkColumnInsertedInDashboard("Platform Product");
				// Clicking on Proposals module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Creating new proposal
				planisware.CreateNewEngineeringProjectUntilApply();
				// Clicking on Home page of proposal module
				planisware.clickOnModuleHomePage("Proposals");
				// Inserting Platform Product
				planiswareGlobalModule.InsertAfterNameFieldInDashboard("Platform Name");
				// Validating Column Value
				planiswareGlobalModule.checkColumnInsertedInDashboard("Platform Name");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project module, validate Hours and Expenditure tab values.
	// BU Deployment Requirement 59 - validating using Project Manager role
	@Test
	public void TC107_Global_ProjectModule_ValidateHoursAndExpenditure() throws Exception {
		String testCaseName = "TC107_Global_ProjectModule_ValidateHoursAndExpenditure";
		Map<String, String> rolesID = new LinkedHashMap<>();
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Clicking on Activities tab
				planisware.clickOnActivitiesTab();
				// clicking on planned hours
				planisware.clickOnPlannedHours();
				// Entering planned hours
				planisware.enterPlannedHours(excelData, testCaseName);
				// Selecting Project baseline page
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// validating varience column
				planiswareGlobalModule.validateVarianceColumn(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Add the
	 * Landing zone page. Verify editing fields displayed in the table.
	 */
	public void TC42_PLW_Global_Project_verifyingEditinLandingZonePage() throws Exception {
		String testCaseName = "TC42_PLW_Global_Project_verifyingEditinLandingZonePage";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Landing page
				planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
				// Clicking on the part number Button and create new part number
				planiswareGlobalModule.clickOnManagePartNumberButtonAndCreatePartNumber(excelData, testCaseName);
				// Clicking on the part number dropdown and select value
				planiswareGlobalModule.choosePartNumberForInput(excelData, testCaseName);
				// Clicking on the part number 1 dropdown and select value
				planiswareGlobalModule.choosePartNumber1ForInput(excelData, testCaseName);
				// Verify editing fields displayed in the table
				planiswareGlobalModule.editLandingZoneFields(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * In Landing zone page >do few update > save it > In REQuest page sumit the
	 * gate and approve it > navigate to portfolio reporting module > select the
	 * portfolio > navigate to lanfing zone hiSTORY >search for the project number >
	 * verify the updated should reflect in this page.
	 */
	public void TC41_PLW_Global_Project__verifyUpdatedLandingZoneReflectInPortfolioPage() throws Exception {
		String testCaseName = "TC41_PLW_Global_Project__verifyUpdatedLandingZoneReflectInPortfolioPage";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Landing page
				planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
				// Clicking on the part number Button and create new part number
				planiswareGlobalModule.clickOnManagePartNumberButtonAndCreatePartNumber(excelData, testCaseName);
				// Clicking on the part number dropdown and select value
				planiswareGlobalModule.choosePartNumberForInput(excelData, testCaseName);
				// Clicking on the part number1 dropdown and select value
				planiswareGlobalModule.choosePartNumber1ForInput(excelData, testCaseName);
				// Verify editing fields displayed in the table
				planiswareGlobalModule.editLandingZoneFields(excelData, testCaseName);
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
				// Navigating to the Portfolio Reporting module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// Click on Landing Zone History
				planiswareGlobalModule.clickOnLandingZoneHistory();
				// Search for the project number in activities filter
				String createdProjectNumber = planisware.getProjectNumberCreatedAC();
				System.out.println("Created Project Number is: " + createdProjectNumber);
				planisware.filterColumnInTable(createdProjectNumber, "Project Number");
				// Verify the updated values in Landing Zone History
				planiswareGlobalModule.verifyInLandingZoneHistory(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Go to
	 * the Risk section. Verify the fields displayed in the Risk view.
	 */
	public void TC18_PLW_Global_Project_VerifyingRiskView() throws Exception {
		String testCaseName = "TC18_PLW_Global_Project_VerifyingRiskView";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// story 296
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating on Risks
				planiswareGlobalModule.clickOnRisks();
				// Click on new Risks button
				planiswareGlobalModule.clickOnNewRisks();
				// Verifying all the fields present on Risk page
				planiswareGlobalModule.verifyRiskPageFields(excelData, testCaseName);
				// Close the Issues page
				planisware.closePopUp();
				// Verify the columns present in Risk view
				planiswareGlobalModule.verifyRiskColumns(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Add the
	 * Landing zone page. Part Number value1 should not match with Part number value
	 * 2.
	 */
	public void TC40_PLW_Global_Project__LandingZone_partNumberDifferentValues() throws Exception {
		String testCaseName = "TC40_PLW_Global_Project__LandingZone_partNumberDifferentValues";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Landing page
				planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
				// Clicking on the part number Button and create new part number
				planiswareGlobalModule.clickOnManagePartNumberButtonAndCreatePartNumber(excelData, testCaseName);
				// Clicking on the part number dropdown and select value
				planiswareGlobalModule.choosePartNumberForInput(excelData, testCaseName);
				// Clicking on the part number1 dropdown and select value
				planiswareGlobalModule.choosePartNumber1ForInput(excelData, testCaseName);
				// Method to verify that PartNumber1 value is not available in PartNumber2
				// dropdown
				planiswareGlobalModule.verifyPartNumber1NotInPartNumber2(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Navigate to home module
	@Test
	public void TC00_PLW_Global_HomeModule_navigation() throws Exception {
		String testCaseName = "TC00_PLW_Global_HomeModule_navigation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("PACTEUsername"), prop.getProperty("PACTEID"));
		rolesID.put(prop.getProperty("SponserTEUsername"), prop.getProperty("SponserTEID"));
		rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMemberTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.navigateToHomeModule();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// verify all document details and Display ProjectNumber And Name In
	// ProjectFilter
	@Test
	public void TC73_Global_HomeModule_VerifyAllDocumentsDetails_VerifyProjectFilter() throws Exception {
		String testCaseName = "TC73_Global_HomeModule_VerifyAllDocumentsDetails_VerifyProjectFilter";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "Documents");
				// select project from dropdown
				planisware.selectProjectFromDropdown(excelData);
				// Create Document and verify Document created successfully
				planisware.createDocument();
				planisware.VerifyAllDocumentsDetails(excelData, testCaseName);
				// verify Project filter display Project number and name
				planiswareGlobalModule.VerifyProjectFilterDisplayProjectNumberAndName();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * After launching the URL, create a project and navigate to the Project icon.
	 * Add the columns to the project table, then verify whether the columns are
	 * editable.
	 */
	@Test
	public void TC95_PLW_Global_CreateProjectAddTheFields() throws Exception {
		String testCaseName = "TC95_PLW_Global_CreateProjectAddTheFields";
		List<String> unlockedColumns = Arrays.asList("Cost on Quality %", "Launch on Cost", "Launch on Quality");
		List<String> lockedColumns = Arrays.asList("Cost On Quality BAC", "Launch on Cost BAC",
				"Launch on Quality BAC");
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				// planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the columns for the projects table
				planisware.addColumnsInTable("Cost On Quality BAC", "PAC");
				planisware.addColumnsInTable("Launch on Cost BAC", "PAC");
				planisware.addColumnsInTable("Launch on Quality BAC", "PAC");
				planisware.addColumnsInTable("Cost on Quality %", "PAC");
				planisware.addColumnsInTable("Launch on Cost", "PAC");
				planisware.addColumnsInTable("Launch on Quality", "PAC");
				planisware.verifyTheColumnsAreEditable();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC01_PLW_Global_HomeModulesMessage() throws Exception {
		String testCaseName = "TC01_PLW_Global_HomeModulesMessage";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
//STORY 321- Hide Home > Messages. Allows user to Approve/Redirect without info for PAC.							
				// verify messages not present
				planiswareGlobalModule.verifyPageIsNotPresent(excelData, testCaseName, "Messeges");
//STORY 99-Overdue Deliverables & Notifications.			
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
//				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Create Project
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the stage and Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Switch to Deliverables tab
				String Tab2 = excelData.get("TabName");
				planisware.switchToTab(excelData, testCaseName, Tab2);
				// Create Overdue Deliverables
				planiswareGlobalModule.createNewDeliverable(excelData, testCaseName);
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating to the Overdue Deliverables
				planiswareGlobalModule.clickOnOverdueDeliverables();
				// Verifying all the fields in the Overdue Deliverables page
				planiswareGlobalModule.verifyOverdueDeliverables(excelData, testCaseName);
				// STORY 48- Red Flag -  Issue
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to issue tab
				planisware.navigateToIssueTab();
				// create RedFlag Issues
				planisware.createRedFlagIssue(excelData, testCaseName);
				// Navigate to home model
				planisware.navigateToHomeModule();
				// Navigate to WorkBoxPage
				planisware.selectPageSelection(excelData, testCaseName, "Workbox");
				// Verify notification created
				planisware.notificationOfRedFlag(excelData, testCaseName);
				// STORY 263 - Home Risk Module - Project Filter works
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// create Risk
				planisware.createRisk(excelData, testCaseName, entry.getValue());
				// Navigate to home model
				planisware.navigateToHomeModule();
				// Navigate to Risk Page
				planisware.selectPageSelection(excelData, testCaseName, "Risks");
				// select project from dropdown
				planisware.selectProjectFromDropdown(excelData);
				// verify risk is present
				planisware.verifyRiskIsPresent(excelData, testCaseName, testCaseName);
// STORY 40
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Switch to data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to action Item
				planisware.navigateToActionItem(excelData, testCaseName);
				planisware.createActionItem(entry.getValue(), testCaseName);
				// Navigate to home module
				planisware.navigateToHomeModule();
				// Navigate to WorkBoxPage
				planisware.selectPageSelection(excelData, testCaseName, "Workbox");
				// Verify notification created
				planiswareGlobalModule.notificationOfActionItem(excelData, testCaseName);
			}
//STORY 63 - As a Timecard user I want to see a notification on my Workbox to inform me of upcoming timecards I can fill out.				
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID2.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
			for (Map.Entry<String, String> entry : rolesID2.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "TimeCard");
				// Switch to workBook page
				planisware.selectPageSelection(excelData, testCaseName, "Workbox");
				// verify Notification for Timecard
				planiswareGlobalModule.notificationForTimecard(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Launch the url. Verify Projects module is not present. click on add module
	 * button. Verify projects module not present.
	 */
	public void TC116_PLW_Global_Program__ProgramoduleShouldNotBePresent() throws Exception {
		String testCaseName = "TC116_PLW_Global_Program__ProgramoduleShouldNotBePresent";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PACTEUsername"), prop.getProperty("PACTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.verifyModuleNotPresent("Programs");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Go to
	 * the Issues section. Verify the fields displayed in the Issues view and also
	 * verify the dropdown values.
	 */
	public void TC17_PLW_Global_Project_VerifyingIssuesView() throws Exception {
		String testCaseName = "TC17_PLW_Global_Project_VerifyingIssuesView";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Clicking on Issues
				planiswareGlobalModule.clickOnIssues();
				// Click on new Issues Button
				planiswareGlobalModule.clickOnNewIssuesButton();
				// Verify all the fields present on Issues page
				planiswareGlobalModule.verifyIssuesPageColumns(excelData, testCaseName);
				// Verify Category dropdown values
				planiswareGlobalModule.assertCategoryDropdownValues();
				planiswareGlobalModule.assertStatusDropdownValues();
				planiswareGlobalModule.assertPriorityDropdownValues();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Create new project. Navigate to Request page
	 * and click on new project Change button. Verify Reason Code as mandatory
	 * field.
	 */
	public void TC90_PLW_Global_Project_VerifyingReasonCodeAsMandatoryField() throws Exception {
		String testCaseName = "TC90_PLW_Global_Project_VerifyingReasonCodeAsMandatoryField";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Click on New Project Change
				planiswareGlobalModule.clickOnNewProjectChange();
				// verify Reason Code as mandatory field
				planiswareGlobalModule.verifyOnlyReasonCodeIsRequired();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Add resource in resource tab and replace resource in portfolio module #AUT
	 * SPRINT 2- STORY 65 Validating using PJM role
	 */
	@Test
	public void TC49_Global_ProjectModule_AddResource() throws Exception {
		String testCaseName = "TC49_Global_ProjectModule_AddResource";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Properties Page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Resources
				planisware.clickOnResourcesTab(excelData, testCaseName);
				// Adding Resource to Project
				planisware.selectResource(excelData, "Peter");
				// Selecting data Page
				planisware.selectPageSelection(excelData, testCaseName, "Assignment");
				// Adding Hours for Resource
				planisware.addHoursForResources(excelData, testCaseName);
				// Selecting Portfolio Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Clicking on Configured Reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// clicking on Replace Resource
				planisware.clickOnReplaceResources(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Add resource in resource tab and replace resource in portfolio module #AUT
	 * SPRINT 2- STORY 65 Validating using PJM role
	 */
	@Test
	public void TC104_Global_ProjectModule_AddResource() throws Exception {
		String testCaseName = "TC104_Global_ProjectModule_AddResource";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Properties Page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Resources
				planisware.clickOnResourcesTab(excelData, testCaseName);
				// Adding Resource to Project
				planisware.selectResource(excelData, "Peter");
				// Selecting data Page
				planisware.selectPageSelection(excelData, testCaseName, "Assignment");
				// Adding Hours for Resource
				planisware.addHoursForResources(excelData, testCaseName);
				// Selecting Portfolio Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Clicking on Configured Reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// clicking on Replace Resource
				planisware.clickOnReplaceResources(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// verify Issues
	@Test
	public void TC04_Global_HomeModule_verifyIssues() throws Exception {
		String testCaseName = "TC04_Global_HomeModule_verifyIssues";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// create issue
				planisware.createIssueForProject(excelData, testCaseName);
				planisware.selectdropdownInPopup("Priority");
				planiswareGlobalModule.verifyDropdownValuesForIssue(excelData, "Priority");
				planiswareGlobalModule.selectDropdownOptionsInIssuePopup("High");
				planiswareGlobalModule.selectdropdownInPopup("Status");
				planiswareGlobalModule.verifyDropdownValuesForIssue(excelData, "Status");
				planiswareGlobalModule.selectDropdownOptionsInIssuePopup("Open");
				planiswareGlobalModule.selectdropdownInPopup("Deadline");
				// Verify user should be able to see the calendar to select the date.
				planisware.verifyCalenderIsPresent();
				planisware.selectdropdownInPopup("Category");
				planiswareGlobalModule.verifyCatagoryNames(excelData, testCaseName);
				planisware.selectDropdownOptionInpopup(excelData.get("Business"));
				planiswareGlobalModule.navigateToOutcome(excelData, testCaseName);
				planiswareGlobalModule.enterValueOnOutcomeTab(excelData, testCaseName);
				planisware.navigateToDocumentsAndCreateDocument(excelData, testCaseName);
				planisware.ClickOnIssuePopOk();
				planisware.exitProxy(excelData, testCaseName);
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// verify actionItem Table columns
	@Test
	public void TC99_Global_ProjectModule_VerifyActionItemTableColumns() throws Exception {
		String testCaseName = "TC99_Global_ProjectModule_VerifyActionItemTableColumns";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			// Select proxy
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ProjectManagerUsername"),
					prop.getProperty("ProjectManagerTEID"));
			// Select data page
			planisware.selectPageSelection(excelData, testCaseName, "My Actions");
			// verify Action Item table columns
			planiswareGlobalModule.VerifyActionItemTableColumns(excelData, testCaseName);
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// Select proxy for non pac Approver Login with Program Manager
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ProgramManagerUsername"),
					prop.getProperty("ProgramManagerTEID"));
			// Navigate to project Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// create project
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// select data page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// Navigate to action Item
			planisware.navigateToActionItem(excelData, testCaseName);
			planisware.createActionItemWithSourcePacMeeting(prop.getProperty("ProgramManagerTEID"), testCaseName);
			// validate messege
			planiswareGlobalModule.validateMessage(excelData, testCaseName);
			planisware.closePopup();
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// select user with PMO
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PMOUsername"),
					prop.getProperty("PMOTEID"));
			// Navigate to project Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// create project
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// select data page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// Navigate to action Item
			planisware.navigateToActionItem(excelData, testCaseName);
			planisware.createActionItemWithSourcePacMeeting(prop.getProperty("PMOTEID"), testCaseName);
			planisware.closePopup();
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Verify Assignments
	@Test
	public void TC05_Global_ProjectModule_verifyMyAssignments() throws Exception {
		String testCaseName = "TC05_Global_ProjectModule_verifyMyAssignments";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Properties Page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Navigate to resource tab
				planisware.clickOnResourcesTab(excelData, testCaseName);
				// select resources
				planisware.selectResource(excelData, testCaseName);
				// Navigate to Assignments Page
				planisware.selectPageSelection(excelData, testCaseName, "Assignments");
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// Select Proxy user option for Enhanced Team Member
				planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("TimeCardUsername"),
						prop.getProperty("TimeCardTEID"));
				// Navigate to Assignments Page
				planisware.selectPageSelection(excelData, testCaseName, "My Assignments");
				// verify activity added for resource
				planisware.verifyActivityAddedInMyassignments(excelData, testCaseName);
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Properties tab verify all tab details
	@Test
	public void TC29_PLW_Global_ProjectModules_VerifyPropertiesTabDetails() throws Exception {
		String testCaseName = "TC29_PLW_Global_ProjectModules_VerifyPropertiesTabDetails";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select the Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Verifying the tabs under Properties tab
				// Definition Tab is present in Properties page
				planisware.verifingTabDisplayed("Definition");
				// Rights & responsibilities Tab is present in Properties page
				planisware.verifingTabDisplayed("Rights & responsibilities");
				// Information Tab is present in Properties page
				planisware.verifingTabDisplayed("Information");
				// Resources Tab is present in Properties page
				planisware.verifingTabDisplayed("Resources");
				// Gate Approvers Tab is present in Properties page
				planisware.verifingTabDisplayed("Gate Approvers");
				// External Links Tab is present in Properties page
				planisware.verifingTabDisplayed("External Links");
				// BU Fields Tab is present in Properties page
				planisware.verifingTabDisplayed("BU Fields");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// validate the user can able to add and insert the column in the project data
	// page
	@Test
	public void TC92_PLW_Global_ProjectModuleVerifyAddColumns() throws Exception {
		String testCaseName = "TC92_PLW_Global_ProjectModuleVerifyAddColumns";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Following Methods to Validating the User can be able to add and insert the
				// column in the project data page table
				// Adding the NPS Contribution column in the project data page table
				planisware.addingHiddenColumnInTable("NPS Contribution");
				// Adding Business Justification column in the project data page table
				planisware.addingHiddenColumnInTable("Business Justification");
				// Adding Project Priority column in the project data page table
				planisware.addingHiddenColumnInTable("Project Priority");
				// Adding Must do column in the project data page table
				planisware.addingHiddenColumnInTable("Must do");
				// Adding Export Restricted / Customer Restricted column in the project data
				// page table
				planisware.addingHiddenColumnInTable("Export Restricted / Customer Restricted");
				// Adding Export Restriction column in the project data page table
				planisware.addingHiddenColumnInTable("Export Restriction");
				// Adding Project Leverage column in the project data page table
				planisware.addingHiddenColumnInTable("Project Leverage");
				// Adding Platform Product column in the project data page table
				planisware.addingHiddenColumnInTable("Platform Product");
				// Adding Software Category column in the project data page table
				planisware.addingHiddenColumnInTable("Software Category");
				// Adding Reason Code column in the project data page table
				planisware.addingHiddenColumnInTable("Reason Code");
				// Adding Sales % Per Region AMER column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region AMER");
				// Adding Sales % Per Region ANZ column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region ANZ");
				// Adding Sales % Per Region AP column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region AP");
				// Adding Sales % Per Region CHINA column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region CHINA");
				// Adding Sales % Per Region EMEA column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region EMEA");
				// Adding Sales % Per Region SAM column in the project data page table
				planisware.addingHiddenColumnInTable("Sales % Per Region SAM");
				// Adding Revised Plan G5 Date column in the project data page table
				planisware.addingHiddenColumnInTable("Revised Plan G5 Date");
				// Adding Exemption Reason column in the project data page table
				planisware.addingHiddenColumnInTable("Exemption Reason");
				// Adding Business Value/Impact column in the project data page table
				planisware.addingHiddenColumnInTable("Business Value/Impact");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * PHASE 1 SPRINT 2-STORY 30 Project Module >Create new project and click on the
	 * folder >Navigate to “Activities” tab > right click to insert a column > Click
	 * “Insert After” > Add “Delegated to” > Verify able to add team member for task
	 */
	public void TC87_Global_Verifyabletoadddelegateteamtomember() throws Exception {
		String testCaseName = "TC87_Global_Verifyabletoadddelegateteamtomember";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Landing page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// add column for Delegated to
				planiswareGlobalModule.addingDelegatedToinDataPage(excelData, testCaseName);
				// Method to add team member in added field
				planiswareGlobalModule.addMemberunderDelegatedToColumn("DelegatedToUser");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Make Planned Expenditures from P&L read-only. REQ-349 Validating using
	 * Resource/Project Manager, Finance,PMO, PJM role
	 */
	@Test
	public void TC63_Global_ProjectModule_MakeFieldReadOnly() throws Exception {
		String testCaseName = "TC63_Global_ProjectModule_MakeFieldReadOnly";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting P&L Page
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				// Clicking on Update Project With Workbook Values
				planiswareGlobalModule.clickOnUpdateProjectWithWorkbookValues(excelData, testCaseName);
				// Selecting Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Selecting PlannedExpenditures
				planiswareGlobalModule.clickOnplannedExpenditures();
				// Validating field is read Only
				planiswareGlobalModule.validateFieldIsReadOnly();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Create new project. Navigate to Request page
	 * and click on new gae request button. Navigate to PAC module > History page>
	 * In the toolbar select your PAC > Find your request > Look at the column
	 * called decision date.
	 */
	public void TC46_PLW_Global_Project_VerifyingAddDecisionDatetothePACHistoryPage() throws Exception {
		String testCaseName = "TC46_PLW_Global_Project_VerifyingAddDecisionDatetothePACHistoryPage";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Navigating to the PAC module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Navigating to History page
				planisware.selectPageSelection(excelData, testCaseName, "History");
				// verify the presence of decision date column
				planiswareGlobalModule.verifyPresenceOfDecisionDate();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Fill all
	 * the mandatory details. Navigate to Data page-> Risk block -> create risk.
	 * navigate to request page and verify ppt downloadable
	 */
	public void TC38_PLW_Global_Project_VerifyingPACPreReadRiskBlock() throws Exception {
		String testCaseName = "TC38_PLW_Global_Project_VerifyingPACPreReadRiskBlock";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			// story 149
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project name
				planisware.projectNameSelection();
				// Switch to Information tab
				planisware.clickOnInformation(excelData, testCaseName);
				// method to fill RDG, Export And Product Line Name
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "Export Restriction",
						"Export Restriction");
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "RDG Name", "RDG Name");
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "Product Line Name",
						"Product Line Name");
				// click on Ok button
				planisware.clickOnOk();
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating on Risks
				planiswareGlobalModule.clickOnRisks();
				// Click on new Risks button
				planiswareGlobalModule.clickOnNewRisks();
				// Fill the Risks form
				planiswareGlobalModule.fillRisksForm(excelData, testCaseName);
				// Check Red flag
				planiswareGlobalModule.checkTheRedFlagInRiskPage();
				// close risk pop up
				planisware.closePopup();
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Navigating to the PAC module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Adding the PAC review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				planisware.verifyFileDownloadFromExcelInPAC(excelData, testCaseName, "FileName Prefix", ".pptx");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Go to
	 * the Issues section. Verify the fields displayed in the Issues view.
	 */
	public void TC16_PLW_Gobal_ProjectModules_VerifyingActionsView() throws Exception {
		String testCaseName = "TC16_PLW_Gobal_ProjectModules_VerifyingActionsView";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Switching to the Data tab
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating to the action items
				planiswareGlobalModule.clickOnActionItems();
				// Clicking on New Actions Item Button
				planiswareGlobalModule.clickOnNewActionItemButton();
				// Verifying all action items
				planiswareGlobalModule.verifyActionsPageColumns(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Navigate to the Projects module. Select and open a specific project. Fill all
	 * the mandatory details. Navigate to Data page-> issues -> create issue.Check
	 * the Red flag. Create the request. navigate to PAC module and verify ppt
	 * downloadable for your request
	 */
	public void TC35_PLW_Global_Project_VerifyingRequestPagePDFDownloadable() throws Exception {
		String testCaseName = "TC35_PLW_Global_Project_VerifyingRequestPagePDFDownloadable";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("ResourceManagerUsername"), prop.getProperty("ResourceManagerTEID"));
		try {
			// story 266 and 440
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project name
				planisware.projectNameSelection();
				// Switch to Information tab
				planisware.clickOnInformation(excelData, testCaseName);
				// method to fill RDG, Export And Product Line Name
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "Export Restriction",
						"Export Restriction");
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "RDG Name", "RDG Name");
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "Product Line Name",
						"Product Line Name");
				// click on Ok button
				planisware.clickOnOk();
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating on Risks
				planiswareGlobalModule.clickOnIssues();
				// Click on new Risks button
				planiswareGlobalModule.clickOnNewIssuesButton();
				// Fill the Risks form
				planiswareGlobalModule.fillIssuesForm(excelData, testCaseName);
				// Check Red flag
				planiswareGlobalModule.checkTheRedFlagInIssuesPage();
				// close risk pop up
				planisware.closePopup();
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Navigating to the PAC module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Adding the PAC review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				planisware.verifyFileDownloadFromExcelInPAC(excelData, testCaseName, "FileName Prefix", ".pptx");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// validate notification for timecard
	@Test
	public void TC81_PLW_Global_TimeCard_ModuleValidate_timecard() throws Exception {
		String testCaseName = "TC81_PLW_Global_TimeCard_ModuleValidate_timecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Navigating to the Home page
				planisware.planiswareHomePage(excelData, testCaseName);
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// To click on Timecard Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To submit hours in Timecard Module
				planiswareGlobalModule.submitHoursForWeekinTimecardModule(excelData, testCaseName);
				// Switch to workBook page
				planisware.selectPageSelection(excelData, testCaseName, "Workbox");
				// verify Notification for Timecard
				planiswareGlobalModule.notificationForMissingTimecard(excelData, testCaseName);
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To remove hours in Timecard Module
				planisware.removehoursinTimecardModule(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// verify projects with portfolio filter
	@Test
	public void TC105_Global_ProjectModule_ShowAllProjectWithPortfolioSelection() throws Exception {
		String testCaseName = "TC105_Global_ProjectModule_ShowAllProjectWithPortfolioSelection";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		// PMO
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// create Project
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// check buisness status
				planisware.checkBusinessStatus(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequestForCancel(excelData, testCaseName);
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// log in as pac approver
				planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("SupportTEUsername"),
						prop.getProperty("SupportTEID"));
				// select Pac Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// select pac review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// select pac dropdown value
				planiswareGlobalModule.clickOnPacDropdownAndSelectPac(excelData, testCaseName);
				// add project Number column
				planisware.addColumnsInTable("Project Number", "Project Name");
				// filter project Number
				planisware.searchWithProjectNumber(excelData, testCaseName);
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequestFromPac();
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// verify status
				planisware.checkBusinessStatusForCancel(excelData, "Pending Cancelation");
			}
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// REQ 440 -Resource/Project Mgr (ENGG)- able to submit the Project Change
	// Request.
	@Test
	public void TC34_Global_ProjectModule_verifyRequests() throws Exception {
		String testCaseName = "TC34_Global_ProjectModule_verifyRequests";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		;
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// REQ 440 -Resource/Project Mgr (ENGG)- able to submit the Project Change
			// Select Proxy user option
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ResourceProjectManagerUsername"),
					prop.getProperty("ResourceProjectManagerTEID"));
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// click on project folder Icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Adding the Request page
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// Clicking on New Gate Request Button
			planiswareGlobalModule.clickOnNewChangeRequestButton();
			// create Project change Request
			planiswareGlobalModule.createNewProjectChangeRequest(excelData, testCaseName);
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// Story84/REQ 337/REQ 139- BU Admin needs ability to approve/redirect projects
			// within their business unit.
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PMOUsername"),
					prop.getProperty("PMOTEID"));
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// click on project folder Icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Adding the Request page
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// Clicking on New Gate Request Button
			planiswareGlobalModule.clickOnNewGateRequestButton();
			// create request for approve
			planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
			// insert created by and creation date
			planisware.addColumnsInTable("Creation Date", "Recommendation");
			planisware.addColumnsInTable("Created By", "Recommendation");
			// verify creation date and created by
			planiswareGlobalModule.verifyCreationDateAndCreatedBy(excelData, prop.getProperty("PMOTEID"));
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
//			 Login as BU Admin to approve it
			// log in as pac approver
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("SupportTEUsername"),
					prop.getProperty("SupportTEID"));
			// select Pac Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
			// select pac review page
			planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
			// select pac dropdown value
			planiswareGlobalModule.clickOnPacDropdownAndSelectPac(excelData, testCaseName);
			// add project Number column
			planisware.addColumnsInTable("Project Number", "Project Name");
			// filter project Number
			planisware.searchWithProjectNumber(excelData, testCaseName);
			// Approve the created Gate Request
			planiswareGlobalModule.approveGateRequestFromPac();
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// REQ 266-
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PMOUsername"),
					prop.getProperty("PMOTEID"));
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// Open Project information Tab
			planisware.openprojectInfoTab(excelData, testCaseName);
			// Select Product line Name
			planiswareGlobalModule.addProductLineNameInInformation(excelData, testCaseName,
					excelData.get("ProductLineNames").trim());
			// Select rdg Name
			planiswareGlobalModule.addRdgName(excelData, testCaseName, excelData.get("RDGName").trim());
			// select export restriction field
			planiswareGlobalModule.addExportRestrictionField(excelData, testCaseName,
					excelData.get("ExportRestrictionField").trim());
			// applyAndok
			planiswareGlobalModule.clickOnApplyAndOkButton(excelData, testCaseName);
			// click on project folder Icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// select data page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// Navigate to issue tab
			planisware.navigateToIssueTab();
			// create red flag issue
			planisware.createRedFlagIssue(excelData, testCaseName);
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * REQ 242- Update Stage & Gate / Gates to show proper approval to match
	 * workflow. REQ 364 -Stage & Gate Deliverables Tab is showing a Document
	 * (Non-Deliverable) too STORY 52 - Update Current Stage and Current Gate
	 * formulas to show descriptions
	 */
	@Test
	public void TC32_Global_VerifyUpdateStageGate() throws Exception {
		String testCaseName = "TC32_Global_VerifyUpdateStageGate";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// 1.story 364
			// login as PMO
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PMOUsername"),
					prop.getProperty("PMOTEID"));
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
			// Create Deliverable
			planiswareGlobalModule.createDelivarableWithLinkStageAndGate(excelData, testCaseName);
			// Navigating the stage and Gate page
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Verifying Deliverable is present
			planiswareGlobalModule.verifyDeliverableIsPresent(excelData, testCaseName);
			// open deliverable
			planiswareGlobalModule.openDeliverableAndValidateUserSeeDeliverablesOnly(excelData, testCaseName);
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			Thread.sleep(3000);
			// 2.story 52,REQ 242 for PJM and Pac Update Stage & Gate / Gates to show proper
			// approval to match workflow.
			// login as PJM
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ProjectManagerUsername"),
					prop.getProperty("ProjectManagerTEID"));
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// Insert current stage column
			planisware.addColumnsInTable("Current Stage", "Stage & Gate");
			// Insert current gate column
			planisware.addColumnsInTable("Current Gate", "Current Stage");
			// check current stage for project
			planiswareGlobalModule.validateCurrentStage(excelData, testCaseName);
			// validate current gate for Project
			planiswareGlobalModule.validateCurrentGateIsNull(excelData, testCaseName);
			// click on project folder icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Adding the Request page
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// Clicking on New Gate Request Button
			planiswareGlobalModule.clickOnNewGateRequestButton();
			// Create new Gate Request
			planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// log in as pac approver
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("SupportTEUsername"),
					prop.getProperty("SupportTEID"));
			// select Pac Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
			// select pac review page
			planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
			// select pac dropdown value
			planiswareGlobalModule.clickOnPacDropdownAndSelectPac(excelData, testCaseName);
			// add project Number column
			planisware.addColumnsInTable("Project Number", "Project Name");
			// filter project Number
			planisware.searchWithProjectNumber(excelData, testCaseName);
			// Approve the created Gate Request
			planiswareGlobalModule.approveGateRequestFromPac();
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ProjectManagerUsername"),
					prop.getProperty("ProjectManagerTEID"));
			// Navigate to project Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// verify gate status is updated
			planiswareGlobalModule.verifyGateStatusIsUpdated(excelData, testCaseName);
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			Thread.sleep(3000);
//		3.REQ 242- Update Stage & Gate / Gates to show proper approval to match workflow.			
			// Resource/Project Manager
			Map<String, String> rolesID = new LinkedHashMap<>();
			rolesID.put(prop.getProperty("ResourceProjectManagerUsername"),
					prop.getProperty("ResourceProjectManagerTEID"));
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to projects Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// click on project folder Icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				planiswareGlobalModule.createNewGateRequestForCancel(excelData, testCaseName);
				planisware.exitProxy(excelData, testCaseName);
				// log in as pac approver
				planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("SupportTEUsername"),
						prop.getProperty("SupportTEID"));
				// select Pac Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// select pac review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// select pac dropdown value
				planiswareGlobalModule.clickOnPacDropdownAndSelectPac(excelData, testCaseName);
				// add project Number column
				planisware.addColumnsInTable("Project Number", "Project Name");
				// filter project Number
				planisware.searchWithProjectNumber(excelData, testCaseName);
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequestFromPac();
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			Thread.sleep(3000);
			// Program Manager
			// select proxy
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("ProgramManagerUsername"),
					prop.getProperty("ProgramManagerTEID"));
			// Navigate to projects Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// click on project folder Icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Adding the Request page
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// Clicking on New Gate Request Button
			planiswareGlobalModule.clickOnNewChangeRequestButton();
			// create project change request
			planiswareGlobalModule.createNewProjectChangeRequest(excelData, testCaseName);
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// log in as pac approver
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("SupportTEUsername"),
					prop.getProperty("SupportTEID"));
			// select Pac Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
			// select pac review page
			planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
			// select pac dropdown value
			planiswareGlobalModule.clickOnPacDropdownAndSelectPac(excelData, testCaseName);
			// add project Number column
			planisware.addColumnsInTable("Project Number", "Project Name");
			// filter project Number
			planisware.searchWithProjectNumber(excelData, testCaseName);
			// Approve the created Gate Request
			planiswareGlobalModule.approveGateRequestFromPac();
			// exit proxy
			planisware.exitProxy(excelData, testCaseName);
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Global-58- STORY65 To verify Global Permanent projects in Timecard Module To
	 * verify warning message displayed in Timecard Module
	 */
	@Test
	public void TC58_Global_ToverifyGlobalPermanentProjects() throws Exception {
		String testCaseName = "TC58_Global_ToverifyGlobalPermanentProjects";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// To click on Timecard Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify Global Permanent Projects
				planisware.verifyGlobalPermanentProjects(excelData, testCaseName);
				// To remove hours in Global Timecard Module
				planisware.removehoursinGlobalTimecardModule(excelData, testCaseName);
				// To verify warning message in Timecard
				planisware.verifywarningmessageinTimecard(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * AUT UAT - STORY 245 Verify all P&L Actions. click on the P&L Actions after
	 * importing the P&L file for the drop down values Verify the drop down should
	 * show 3 values.
	 */
	@Test
	public void TC27_Global_ToVerifyPandLDropdowndownValues() throws Exception {
		String testCaseName = "TC27_Global_ToVerifyPandLDropdowndownValues";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println("excelData" + excelData);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to P&L page
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// To import P&L in Projects
				planiswareAdmModule.importPandL(excelData, testCaseName);
				// Verify all P&L Actions dropdown values
				planiswareGlobalModule.verifyPandLDropdowndownValues();
				// Exit the Proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Phase-2: UAT / TTT Feedback- REQ 225 verify the Error Message Displayed While
	 * Creating New gate Request verify the Pagename as "Request" in ProjectFolder
	 */
	@Test
	public void TC33_Global_verifyErrorMessageDisplayedWhileCreatingNewRequest() throws Exception {
		String testCaseName = "TC33_Global_verifyErrorMessageDisplayedWhileCreatingNewRequest";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println("excelData" + excelData);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Verify Request Page Name
				planiswareGlobalModule.verifyPageName("Request");
				// Verify Create New Project Change Request with Errors
				planiswareGlobalModule.verifyErrorMessageDisplayedWhileCreatingNewRequest();
				// Exit the Proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Project Module Portfolio Dropdown
	@Test
	public void TC112_PLW_Global_Project_ProtfolioDropdown_IdentifierAndLable() throws Exception {
		String testCaseName = "TC112_PLW_Global_Project_ProtfolioDropdown_IdentifierAndLable";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC112_Global_Project Project Module Portfolio Dropdown Validation");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Validate Portfolio Dropdown in Project Module
				planiswareGlobalModule.projectModulePortfolioDropdownValidation(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validate Name and GateKeepers matches with assigned Gate values
	@Test
	public void TC12_GlobalModule_RightsAndResponsibilities_and_ProjectTypes() throws Exception {
		String testCaseName = "TC12_GlobalModule_RightsAndResponsibilities_and_ProjectTypes";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		String projectType = excelData.get("ProjectType");
		String projectSubType = excelData.get("ProjectSubType");
		System.out.println("TC12_Global_Project  Gatekeepers Validation and " + projectType + " and " + projectSubType
				+ " addition to Dashboard");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Select project Number from dashboard
				planisware.projectNameSelection();
				// Select tab from Project Popup
				planisware.selectTabsFromProjectPopup("Rights & Responsibilities");
				// Select rights & responsibilities and Validate GateKeeper matched with Name
				planiswareGlobalModule.selectRightsAndResponsibilitesToValidateNameAndGateKeeper(excelData,
						testCaseName);
				// delete Existing Column in Project Dashboard for Project Type and Project
				// SubType
				planiswareGlobalModule.deleteExistingProjectTypeProjectSubtypeColumn(excelData, testCaseName);
				// Clicks on Insert After field in Project Dashboard
				planiswareGlobalModule.insertAfterPACFieldInDashboard(excelData, testCaseName);
				// Adding ProjectType and Project SubType to the Dashboard
				planiswareGlobalModule.projectTypeSubTypeCheckboxSelection(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validate Name and GateKeepers matches with assigned Gate values
	@Test
	public void TC85_Global_ResourceModuleDropdownValuShouldPresent() throws Exception {
		String testCaseName = "TC85_Global_ResourceModuleDropdownValuShouldPresent";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println("TC85_Global_Project Project Team and Resource Team Validation");
		// rolesID.put(prop.getProperty("ResourceProjectManagerUsername"),
		// prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Resources");
				// planisware_Global.validate DATA Tab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to Resource List
				planiswareGlobalModule.clickOnResourceListTab(excelData, testCaseName);
				// return to default style
				planiswareGlobalModule.returnToDefaultStyle(excelData, testCaseName);
				// Clicks on Insert After field in Project Dashboard
				planiswareGlobalModule.insertAfterNameFieldInDashboard(excelData, testCaseName);
				// Adding ProjectType and Resource Type to the Dashboard
				planiswareGlobalModule.resourceAndProjectTeamfieldValidation(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Creation of Issue make it red flag and Overdue #REQ 382, REQ 393 validating
	 * using BUAdmin, PJM, PMO, Finance role
	 */
	@Test
	public void TC20_Global_ProjectModule_CreationOfIssue() throws Exception {
		String testCaseName = "TC20_Global_ProjectModule_CreationOfIssue";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Selecting issueTab
				planisware.navigateToIssueTab();
				// Creating Issue
				planisware.createIssueForProject(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Validating P&L KPI in Portfolio. # STORY 267, STORY 82, REQ -352 validating
	 * using BUAdmin, PJM, PMO, Finance role
	 */
	@Test
	public void TC56_Global_PortfolioModule_PLKPI() throws Exception {
		String testCaseName = "TC56_Global_PortfolioModule_PLKPI";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Select P&L page
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				// Upload workbook
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Global28"),
						properties.getProperty("GlobaleP_L"));
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// click on other reports
				planisware.otherReportsDropdown(excelData, testCaseName);
				// click on Project PNL KPI Financials
				planisware.clickOnProjectPNLKPIFinancials(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * In Project go to Rights and Responsibilities tab and navigate to group with
	 * Right permission field and check current role have edit access.
	 */
	@Test
	public void TC57_PLW_Global_PortfolioModule_ProjectSceduleSnapshot_VerifyProjectsAfterApplyingFilter()
			throws Exception {
		String testCaseName = "TC57_PLW_Global_PortfolioModule_ProjectSceduleSnapshot_VerifyProjectsAfterApplyingFilter";
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("currentRole" + excelData.get("Role"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Select the CBC2 level Product Line
				planisware.addingHiddenColumnInTable("Product Line Name");
				planiswareGlobalModule.selectCBC2LevelProductLine("A47-Relays/Timers -- Agastat");
				// Save update
				planisware.clickOnSave();
				// Clicking on Portfolio reporting
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// selecting the project schedule snapshot value in dropdown
				// To click on Project Schedule Snapshot tab
				planisware.clickonTabOptions("Project Schedule Snapshot");
				// Adding the value of ProductLine Item text box
				planisware.adddatInputValue("Product Line Item", "A47-Relays/Timers -- Agastat");
				// Adding the value of ProductLine Item text box
				planisware.adddatInputValue("Portfolio", "My Projects");
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND2(excelData, testCaseName);
				// Select the CBC2 level Product Line
				planisware.addingHiddenColumnInTable("Product Line Name");
				planiswareGlobalModule.selectCBC2LevelProductLine("A47-Relays/Timers -- Agastat");
				// Save update
				planisware.clickOnSave();
				// Clicking on Portfolio reporting
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// selecting the project schedule snapshot value in dropdown
				// To click on Project Schedule Snapshot tab
				planisware.clickonTabOptions("Project Schedule Snapshot");
				// Adding the value of ProductLine Item text box
				planisware.adddatInputValue("Product Line Item", "A47-Relays/Timers -- Agastat");
				// Adding the value of ProductLine Item text box
				planisware.adddatInputValue("Portfolio", "My Projects");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Validating P&L Update after Importing P&L file. # STORY 34, REQ-353
	 * validating using BUAdmin, PJM, PMO, Finance role
	 */
	@Test
	public void TC26_PLW_Global_Project_Export_Import_P_L_Update() throws Exception {
		String testCaseName = "TC26_PLW_Global_Project_Export_Import_P_L_Update";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story:135-Program PNL Consolidation to Display as a Report
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Select P&L page
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				// STORY No: 34
				// Upload workbook
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Global28"),
						properties.getProperty("GlobaleP_L"));
				// Story No: 351 and Story No: 361- Project P&L SnapshotAction button is present
				// Display User ID and Name of who created snapshots if they were done manually.
				planisware.validatingCreatedProjectIsDisplayedInProgramPlanningPage();
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
				// create new program
				planisware.createNewProgramAndSearch(excelData, testCaseName);
				// click on the program folder
				planisware.clickOnProgramfolderIcon(excelData, testCaseName);
				// Navigate to Program Planning
				planisware.selectPageSelection(excelData, testCaseName, "Program Planning");
				// To click on Project tab
				planisware.clickonTabOptions("Project");
				// Adding created project to program
				planisware.addCreatedProjectProgramPlanningPage();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Validating Activity type in task creation. # STORY 12, STORY 18, validating
	 * using BUAdmin, PJM, PMO,
	 */
	@Test
	public void TC23_PLW_Global_Project_Validating_DataPage_taskAssignedHRS() throws Exception {
		String testCaseName = "TC23_PLW_Global_Project_Validating_DataPage_taskAssignedHRS";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story:12-Update Engineering Milestones
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Select Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Click on Activites tab
				planisware.clickonTabOptions("Activities");
				// Story-12:Update Engineering Milestones
				// Validating Task Assigned HRS in Data Page
				planisware.validatingActivityTypeDataIsNotPresent("test");
				// Story-18:Migration key task activity type stage or gate
				// Adding the Key Task columns in Data page
				planisware.addingHiddenColumnInTable("Key Task");
				// Validate the field is editable
				Assert.assertTrue(planisware.checkBooleanFeildIsEditable());
				// Adding the Stage or Gate columns in Data page
				planisware.addingHiddenColumnInTable("Stage or Gate");
				// Validate the field is editable
				planisware.checkFeildIsEditable("Stage or Gate");
				// Adding the Activity Type columns in Data page
				planisware.addingHiddenColumnInTable("Activity Type");
				// Validate the field is editable
				planisware.checkFeildIsEditable("Activity Type");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project module > project > Information tab > Verify for all attributes.
	@Test
	public void TC10_GlobalModule_AttributesAndValue_InformationTab() throws Exception {
		String testCaseName = "TC10_GlobalModule_AttributesAndValue_InformationTab";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project name
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Click on Information tab and validate all attributes
				planiswareGlobalModule.informationTabValidation(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Verify reports in portfolio module # AUT UAT - REQ 114, REQ 112, REQ 111, REQ
	 * 178,BU Deployment - REQ 43, REQ 50 Validating using BUAdmin, PJM, PMO,
	 * Finance role
	 */
	@Test
	public void TC48_Global_PortfolioModule_VerifyReport() throws Exception {
		String testCaseName = "TC48_Global_PortfolioModule_VerifyReport";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting option from filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting option from portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Selecting Configured reports
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// Verifying Growth and Engineering reports
				planisware.clickOnGrowthEngineeringHours(excelData, testCaseName);
				// Verifying planned vs actuals report
				planisware.validatePlannedVersusActualHours(excelData, testCaseName);
				// Verifying replace Resource report
				planisware.clickOnReplaceResources(excelData, testCaseName);
				// Verifying Overdue items escaltions report
				planiswareGlobalModule.clickOnoverdueItemsEscalations(excelData, testCaseName);
				// click on other reports
				planisware.otherReportsDropdown(excelData, testCaseName);
				// click on Project PNL KPI Financials
				planisware.clickOnProjectPNLKPIFinancials(excelData, testCaseName);
				// Verifying Project Schedule snapshot
				planiswareGlobalModule.clickOnProjectScheduleSnapshot(excelData, testCaseName);
				// Selecting Self Service Dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// Verifying actual hours time card in Self service
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours TimeCard");
				// Verifying actual hours in Self service
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	/*
	 * Verify attribute on Home Page # Story 44,Story 54, Story 3, Story 77, ENBL
	 * -66, REQ- 288, REQ - 317,Story -80, REQ 349 Validating using BUAdmin, PJM,
	 * PMO, Finance, Resource Project manager role
	 */
	@Test
	public void TC64_Global_ProjectModule_VerifyAttributeOnHomePage() throws Exception {
		String testCaseName = "TC64_Global_ProjectModule_VerifyAttributeOnHomePage";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				// Clicking on Update Project With Workbook Values
				planiswareGlobalModule.clickOnUpdateProjectWithWorkbookValues(excelData, testCaseName);
				// Selecting Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Selecting PlannedExpenditures
				planiswareGlobalModule.clickOnplannedExpenditures();
				// Validating field is read Only
				planiswareGlobalModule.validateFieldIsReadOnly();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * After launching the URL, create a project and navigate to the Project icon.
	 * Add a hyperlink to the Project Overview
	 */
	public void TC96_Global_ProjectModule_PAC_Module_Review_Page_HyperLink_Page() throws Exception {
		String testCaseName = "TC96_Global_PAC_Module_Review_Page_HyperLink_Page";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
//					 Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
//						 Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project name
				planisware.projectNameSelection();
				// Switch to Information tab
				planisware.clickOnInformation(excelData, testCaseName);
				// method to fill RDG, Product Line Name
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "RDG Name", "RDG Name");
				planiswareGlobalModule.fillMandatoryDetails(excelData, testCaseName, "Product Line Name",
						"Product Line Name");
				// click on Ok button
				planisware.clickOnOk();
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Stage & gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Switch to Gate G1
				planiswareAutModule.switchOnGateG1();
				// Unchecking the check boxes from the mandatory coloumn
				planiswareAutModule.unChecktheCheckBoxesInMandatoryColumnForG1();
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Navigating to the PAC module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Search to the project in PAC module and click on it
				planisware.searchProjectonPACModule();
				// Validate Fields from Tile Overview Page
				planiswareGlobalModule.clickTileOverView(excelData, testCaseName);
				// Validate fields in Tile Overview Page
				planiswareGlobalModule.validateOnTileOverViewElements(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Import P&L and update the workbook, and update Baseline details
	@Test
	public void TC88_Global_ProjectModule_PLUpdateWorkbook() throws Exception {
		String testCaseName = "TC88_Global_ProjectModule_PLUpdateWorkbook";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// update workbook
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Global28"),
						properties.getProperty("GlobaleP_L"));
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// update baseline
				planiswareGlobalModule.updateBaselineDetails(excelData, testCaseName);
				// Click on Portfolio Reporting module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Select Portfolio from Filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Select specific Portfolio from Portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on Configured reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// validate baseline variance
				planiswareGlobalModule.validateBaseLineVariance(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Create new Requirement and validate its displayed in Requirement Dashboard
	@Test
	public void TC80_Global_ProjectModule_RequirementValidation() throws Exception {
		String testCaseName = "TC80_Global_ProjectModule_RequirementValidation";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Selecting PlannedExpenditures
				planiswareGlobalModule.clickOnRequirementsTab(excelData, testCaseName);
				// Validating field is read Only
				planiswareGlobalModule.fillRequirementsTabPopup(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback-REQ 238, STORY 327, STORY 158, REQ 230, REQ 294,
	// STORY 133
	@Test
	public void TC07_PLW_Global_Project_ValidatingProjectCreationPop() throws Exception {
		String testCaseName = "TC07_PLW_Global_Project_ValidatingProjectCreationPop";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOManagerUsername"), prop.getProperty("PMOManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback- STORY 423, REQ 348, STORY 40, STORY 39, BUG 239,
	@Test
	public void TC14_PLW_Global_Project_ActionItems_PACMeeting() throws Exception {
		String testCaseName = "TC14_PLW_Global_Project_ActionItems_PACMeeting";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOManagerUsername"), prop.getProperty("PMOManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Home module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "HOME");
				// Navigating to the My Actions Page
				planisware.selectPageSelection(excelData, testCaseName, "My Actions");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback -REQ 470, REQ 393, REQ 459, REQ 324, STORY 34,
	// REQ 412,STORY 38, REQ 262, STORY 196, STORY 42, STORY 36, STORY 37, STORY 19
	@Test
	public void TC19_PLW_Global_Project_Validating_Risk_RedFlag() throws Exception {
		String testCaseName = "TC19_PLW_Global_Project_Validating_Risk_RedFlag";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2:UAT/TTT Feedback - STORY 100 AUT UAT - REQ 118
	@Test
	public void TC30_PLW_Global_ProjectModules_VerifyDocumentDeliverableCreation() throws Exception {
		String testCaseName = "TC30_PLW_Global_ProjectModules_VerifyDocumentDeliverableCreation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Documents Page
				planisware.selectPageSelection(excelData, testCaseName, "Documents");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback- REQ 243, REQ 388, STORY 96, AUT UAT - REQ 181,
	// REQ 172, STORY 59
	@Test
	public void TC31_PLW_Global_ProjectModules_VerifyGateKeeperAndPlannedDateOnStageAndGatePage() throws Exception {
		String testCaseName = "TC31_PLW_Global_ProjectModules_VerifyGateKeeperAndPlannedDateOnStageAndGatePage";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Stage & Gate Page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback-STORY 89
	@Test
	public void TC36_PLW_Global_ProjectModules_VerifyRequestPageProjectSubmission() throws Exception {
		String testCaseName = "TC36_PLW_Global_ProjectModules_VerifyRequestPageProjectSubmission";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Request Page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback - REQ 474, STORY 124, REQ 268, STORY 401, BU
	// Delpoyment - REQ 1 AUT UAT - REQ 159, REQ 129
	@Test
	public void TC44_PLW_Global_Project_ValidatingBaseLine_PageValues() throws Exception {
		String testCaseName = "TC44_PLW_Global_Project_ValidatingBaseLine_PageValues";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Project Baseline Page
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Phase-2: UAT / TTT Feedback- REQ 283, REQ 269, BUG 255BU Deployment - STORY 2
	// UAT DND - REQ 144, REQ 142, REQ 105
	@Test
	public void TC45_PLW_Global_Proposal_Module() throws Exception {
		String testCaseName = "TC45_PLW_Global_Proposal_Module";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the PAC module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Navigating to the PAC Review Page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// DND - STORY 8 ,BU Deployment - REQ 16, AUT UAT - REQ 161, REQ 160
	@Test
	public void TC25_Global_ProjectModules_VerifyGenericResourcesTabDisplayed() throws Exception {
		String testCaseName = "TC25_Global_ProjectModules_VerifyGenericResourcesTabDisplayed";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Navigating to the Assignments Page
				planisware.selectPageSelection(excelData, testCaseName, "Assignments");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * After launching the URL, verifying the Project Manager field is editable or
	 * not
	 */
	public void TC_Global_94_ProjectManagerFieldIsNotEditable() throws Exception {
		String testCaseName = "TC_Global_94_ProjectManagerFieldIsNotEditable";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
		rolesID.put(prop.getProperty("SponserTEUsername"), prop.getProperty("SponserTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		rolesID.put(prop.getProperty("PACTEUsername"), prop.getProperty("PACTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
//                                   Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
//                                                  Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.verifyProjectManagerFieldIsEditable(entry.getKey());
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
//                                   Login as Resource manager
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID.put(prop.getProperty("ResourceManagerUsername"), prop.getProperty("ResourceManagerTEID"));
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID2.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.verifyModuleNotPresent("Projects");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Launch the url. Verify Resource module is not present. click on add module
	 * button. Verify projects module not present.
	 */
	public void TC84_PLW_Project_Datapage_Pick_upTheResource_Verifyfieldst() throws Exception {
		String testCaseName = "TC84_PLW_Project_Datapage_Pick_upTheResource_Verifyfieldst";
		Map<String, String> excelData = excel.getE2ETestData("Global", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		// Tab names on the Popup
		String[] expectedTabsonPopUp = { "Definition", "Rates", "Availability", "Additional Information" };
		// Login as PJM
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ResourceManagerUsername"), prop.getProperty("ResourceManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Resource");
				// To click on Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Resource list");
				// To click on the data from the first cell in Rosource list table
				planisware.clickOnFirstDataRow();
				// Definition,Rates, Availability,Additional Information Tab is present in
				// popup page
				planisware.verifyTabsAreAvailableOnPopup(expectedTabsonPopUp);
				// closing the popup
				planisware.closeDiscardAndMainPopup();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			// Login as PJM, Finance, Enhanced team member
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID2.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
			rolesID2.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
			rolesID2.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMemberTEID"));
			// Navigating to Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID2.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.verifyModuleNotPresent("Resource");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Launch the url. Verify Resource module is not present. click on add module
	 * button. Verify projects module not present and popup
	 * at'Resource>Data>Resource list'
	 */
	public void TC_Global_47_History_Overview_Module() throws Exception {
		String testCaseName = "TC_Global_47_History_Overview_Module";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("GLOBAL", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.planiswareHomePage(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "P&L");
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_Global47"),
						properties.getProperty("GlobaleP_L"));
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Verify PDF is downloadable
				planiswareGlobalModule.verifyNewRequestPptIsGettingDownloaded(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Override
	@AfterMethod
	public void tearDown(ITestResult result) {
		super.tearDown(result);
	}
}