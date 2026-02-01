package test;

import java.io.FileInputStream;
import java.lang.reflect.Method;
import java.util.LinkedHashMap;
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
import page.planisware_DND_reusables;
import page.planisware_ExcelUtil;
import page.planisware_Global_reusables;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;

/* Pre-requisites for AUT BU Regression Test Cases:
 * All the Test user accounts should be configured with AUT BU using Postman tool.
 * Environment and Execution mode should be updated in Setup.properties File
 */
public class PLANISWARE_AUT_BU extends planisware_setUpEnvironment {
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

	@BeforeMethod
	public void setUp(Method method) {
		super.setUp();
	}

	@Test
	/*
	 * To verify that the NPD type sub options are displayed correctly.
	 */
	public void TC03_PLW_AUT_Project_CheckNPDType() throws Exception {
		String testCaseName = "TC03_PLW_AUT_Project_CheckNPDType";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC03_PLW_AUT_Project_CheckNPDType");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Verify sub options in creating a new project
				planisware.verifySubOptions(excelData, testCaseName);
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
	 * To verify that the correct PAC values are displayed when accessing the
	 * "Definition" section of the Project popup for AUT.
	 */
	public void TC04_PLW_AUT_Project_NewProject_DefinitionSection() throws Exception {
		String testCaseName = "TC04_PLW_AUT_Project_NewProject_DefinitionSection";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC04_PLW_AUT_Project_NewProject_DefinitionSection");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Choosing values in Creating a new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Verify PacDropdownOptions
				planiswareAutModule.verifyPACOptions(excelData, testCaseName);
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
	 * When a user opens a Project and navigates to the Properties section, they
	 * should have access to view and edit the BU fields as well as the External
	 * Links section.
	 */
	public void TC52_PLW_AUT_Project_checkLinksAndBUFields() throws Exception {
		String testCaseName = "TC52_PLW_AUT_Project_checkLinksAndBUFields";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC52_PLW_AUT_Project_checkLinksAndBUFields");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story 78: Accessing BU fields & External Links
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// switch to BU Fields tab
				String Tab2 = excelData.get("TabName2");
				planisware.switchToTab(excelData, testCaseName, Tab2);
				// Verify BU Fields
				planiswareAutModule.verifyAllBUFields(excelData, testCaseName);
				// switch to external links tab
				String Tab1 = excelData.get("TabName1");
				planisware.switchToTab(excelData, testCaseName, Tab1);
				// verify all links in external links tab
				planisware.clickOnExternalLinks(excelData, testCaseName);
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

	// verify issue can created from Risk
	@Test
	public void TC35_AUT_ProjectModule_createIssueFromRisk() throws Exception {
		String testCaseName = "TC35_AUT_ProjectModule_createIssueFromRisk";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// create Risk from issue
				planisware.createRiskForIssueCreation(excelData, testCaseName);
				// open created Risk
				planisware.OpenRiskFromList(excelData, testCaseName);
				// create issue
				planisware.createIssueFromRisk();
				// Navigate to issues Tab
				planisware.navigateToIssueTab();
				// validate issue generated
				planisware.verifyIssueIsPresent(excelData, testCaseName);
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "Risks");
				// Navigate to issue tab
				planisware.addColumnsInTable(properties.getProperty("Identifier"),
						properties.getProperty("Description"));
				// open risk
				planisware.OpenRiskFromList(excelData, testCaseName);
				// Validate status of risk changed
				planisware.checkStatusOfRisk(excelData, testCaseName);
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
	 * AUT SPRINT 2- STORY 19 To Verify AUT Permanent object called Audit
	 * Certification Work present in Timecard Module
	 */
	public void TC75_AUTModules_ToVerifyAUTPermanentobjectinTimecard() throws Exception {
		String testCaseName = "TC75_AUTModules_ToVerifyAUTPermanentobjectinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify AUT Permanent objects in Timecard Module
				planiswareAutModule.verifyAuditCertificationWork(excelData, testCaseName);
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
	 * AUT SPRINT 2- STORY 49 To Verify AUT Permanent objects in Timecard Module
	 */
	public void TC74_AUTModules_ToVerifyAUTPermanentobjectinTimecard() throws Exception {
		String testCaseName = "TC74_AUTModules_ToVerifyAUTPermanentobjectinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify AUT Permanent objects in Timecard Module
				planiswareAutModule.verifyAUTPermanentObjects(excelData, testCaseName);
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
	 * AUT UAT REQ-127, AUT UAT REQ-190 To Verify warning message and no error popup
	 * found in Timecard Module
	 */
	public void TC60_AUTModules_ToVerifyWarningMessageinTimecard() throws Exception {
		String testCaseName = "TC60_AUTModules_ToVerifyWarningMessageinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify warning message in Timecard
				planiswareAutModule.verifywarningmessageinTimecard(excelData, testCaseName);
				// After login Timecard module,there is no error pop up.
				planiswareAutModule.verifyNoErrorpopfoundinTimecard(excelData, testCaseName);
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
	 * AUT SPRINT 2- STORY 58 To Verify AUT Permanent objects in Timecard Module for
	 * past ,present and Future
	 */
	public void TC70_AUTModules_ToVerifyAUTPermanentobjectinTimecard() throws Exception {
		String testCaseName = "TC70_AUTModules_ToVerifyAUTPermanentobjectinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To verify AUT Permanent objects in Timecard Module for present
				planiswareAutModule.verifyAUTPermanentObjects(excelData, testCaseName);
				// Navigate to Past Date and to verify AUT Permanent objects in Timecard Module
				// for past date
				planiswareAutModule.verifyAUTPermanentObjectsforPast(excelData, testCaseName);
				// Navigate to Future Date
				planiswareAutModule.clickonFutureDate(excelData, testCaseName);
				// To verify AUT Permanent objects in Timecard Module for Future
				planiswareAutModule.verifyAUTPermanentObjectsforFuture(excelData, testCaseName);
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
	 * AUT UAT- REQ 97 To Verify No AUT Permanent objects present in add activity
	 * page of Timecard Module
	 */
	public void TC83_AUTModules_ToVerifyNoAUTPermanentobjectinTimecard() throws Exception {
		String testCaseName = "TC83_AUTModules_ToVerifyAUTPermanentobjectinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To Verify No AUT Permanent objects present in add activity page of Timecard
				// Module
				planiswareAutModule.verifyNoAUTPermanentobjectinTimecard(excelData, testCaseName);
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

	// Add New Deliverables in Stage and Gate page to Validate Identification
	// Dropdown. AUT_38
	@Test
	public void TC38_PLW_AUT_Project_CreateNewDeliverable_ValidateIdentificationTab() throws Exception {
		String testCaseName = "TC38_PLW_AUT_Project_CreateNewDeliverable_ValidateIdentificationTab";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC38_PLW_AUT_Project_CreateNewDeliverable_ValidateIdentificationTab");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate Project BaselineTab(excelData, testCaseName);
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

	@Test
	/*
	 * Verify that when Impact = 2 and Probability of Occurrence = 40%, the Exposure
	 * field in the Risk pop-up is correctly calculated as 0.8.
	 */
	public void TC32_PLW_AUT_Project_verifyRisksExposure() throws Exception {
		String testCaseName = "TC32_PLW_AUT_Project_verifyRisksExposure";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Story137: Exposure calculation in Risk
			// Role: PMO TE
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
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating on Risks
				planiswareGlobalModule.clickOnRisks();
				// Click on new Risks button
				planiswareGlobalModule.clickOnNewRisks();
				// Fill the Risks form
				planiswareGlobalModule.fillRisksForm(excelData, testCaseName);
				// Verify Exposure value
				planiswareAutModule.verifyExposureValue(excelData, testCaseName);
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
	 * After creating a project, verify that the Tile Overview section is displayed
	 * correctly. It should include the following elements: Overview (with logo),
	 * Status, Documents, Resources, Project, Issues, Scheduling, Cost, Risks,
	 * Deliverables in the Current Stage, Versions, and Activities.
	 */
	public void TC76_PLW_AUT_Project_tileOverview() throws Exception {
		String testCaseName = "TC76_PLW_AUT_Project_tileOverview";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Story 54: Configure BU Tiles/Overview.
			// Role: PMO TE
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
				// Clicking on tile overview
				planiswareGlobalModule.clickTileOverView(excelData, testCaseName);
				// Verify all tiles in overview page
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

	@Test
	/*
	 * Navigate to programs module -> Create program
	 */
	public void TC29_PLW_AUT_createProgram() throws Exception {
		String testCaseName = "TC29_PLW_AUT_createProgram";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(excelData);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Role: Support TE
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
				// create new program
				planisware.createNewProgramAndSearch(excelData, testCaseName);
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

	// Validate Newly added resources displayed for AUT and global in resource tab
	@Test
	public void TC78_PLW_AUT_Project_NewlyAdded_ResourcesValidation() throws Exception {
		String testCaseName = "TC78_PLW_AUT_Project_NewlyAdded_ResourcesValidation";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC78_AUT_Project's New Resources Validation");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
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
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Properties page - resources tab - New Resources Validation
				planiswareAutModule.validateNewResourcePropertiesTab(excelData, testCaseName);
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
	// In Program Module > Due Date Validation
	public void TC45_PLW_AUT_Project_CreateNewActionItem_DueDateField() throws Exception {
		String testCaseName = "TC45_PLW_AUT_Project_CreateNewActionItem_DueDateField";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC45_AUT_Project Module - Due Date Validation");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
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
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Create New Action Item
				planiswareAutModule.createNewActionItem(excelData, testCaseName);
				// Validate Due Date field is displayed in Action Item Tab by default
				planiswareAutModule.validateDueDateField_ActionItemTab(excelData, testCaseName);
				// click on Return to default style option
				planiswareAutModule.returnToDefaultStyle(excelData, testCaseName);
				// Validate Due Date field is displayed in Action Item Tab
				planiswareAutModule.validateDueDateField_ActionItemTab(excelData, testCaseName);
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

	// verify all AUT defined Generic Resource should present here.
	@Test
	public void TC07_AUT_ProjectModule_VerifyAllgenericResources() throws Exception {
		String testCaseName = "TC07_AUT_ProjectModule_VerifyAllgenericResources";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// reset Parameters
				planisware.resetParameters(excelData, testCaseName);
				// select project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// open project and navigate to Resource tab
				planisware.openProjectResourceTab();
				// open generic resources dropdown
				planisware.openGenericResourceDropdown();
				// verify all AUT defined Generic Resource should present.
				planiswareAutModule.verifygenericResources(excelData, testCaseName);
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

	// verify Project Baseline page details
	@Test
	public void TC10_AUT_ProjectModule_VerifyProjectBaselinePageDetails() throws Exception {
		String testCaseName = "TC10_AUT_ProjectModule_VerifyProjectBaselinePageDetails";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// verify Project Baseline page details
				planiswareAutModule.VerifyProjectBaselinePageDetails(properties.getProperty("RevisedPPAPPlanDate"));
				planiswareAutModule.VerifyProjectBaselinePageDetails(properties.getProperty("ProjectSubtype"));
				planiswareAutModule.VerifyProjectBaselinePageDetails(properties.getProperty("PlannedPPAP@G4Baseline"));
				planiswareAutModule.VerifyProjectBaselinePageDetails(properties.getProperty("Gate6"));
				planiswareAutModule
						.VerifyProjectBaselinePageDetails(properties.getProperty("AverageStandardMargin(Incremental)"));
				planiswareAutModule
						.VerifyProjectBaselinePageDetails(properties.getProperty("AverageStandardMargin(Total)"));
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

	// verify Action item dropdown values for Source,,user should able to create
	// action item
	@Test
	public void TC11_AUT_ProjectModule_ActionItemColumnValidation() throws Exception {
		String testCaseName = "TC11_AUT_ProjectModule_ActionItemColumnValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			properties = planisware.readPropertiesFile();
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate on Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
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
				planisware.clickOnNewActionItem(excelData, testCaseName);
				Thread.sleep(2000);
				planisware.selectdropdownInPopup("Source");
				planisware.verifyDropdownOptionIspresentInPopup(excelData, "Source");
				planisware.selectDropdownOptionInpopup(excelData.get("sourceOption"));
				planisware.selectdropdownInPopup("Functional Area");
				planisware.verifyDropdownOptionIspresentInPopup(excelData, "FunctionalArea");
				planisware.selectDropdownOptionInpopup(excelData.get("FunctionalAreaOption"));
				planisware.selectdropdownInPopup("Completion Date");
				// Verify user should be able to see the calendar to select the date.
				planisware.verifyCalenderIsPresent();
				planisware.closePopup();
				planisware.createActionItem(prop.getProperty("ProjectManagerTEID"), testCaseName);
				planisware.addColumnsInTable(properties.getProperty("CompletionDateColumn"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CalenderWeek"), "Title");
				planiswareAutModule.verifyDateSelectorForCompletionDate(excelData, testCaseName);
				planiswareAutModule.verifyCalenderWeekAutoPopulated();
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

	// verify the Platform Name and Platform Product System will prompt if Platform
	// name is missing
	@Test
	public void TC06_AUT_ProjectModule_platformProductValidation() throws Exception {
		String testCaseName = "TC06_AUT_ProjectModule_platformProductValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// open information tab of project
				planisware.openprojectInfoTab(excelData, testCaseName);
				// select platform Product as Yes and click Apply,verify platform name is
				// mandatory
				planiswareAutModule.platformNameValidation(excelData, testCaseName);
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

	/// For PMO user, Issue Red Flag should be editable
	@Test
	public void TC34_AUT_ProjectModule_verifyRedFlagIssueIsEditable() throws Exception {
		String testCaseName = "TC34_AUT_ProjectModule_verifyRedFlagIssueIsEditable";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to issue tab
				planisware.navigateToIssueTab();
				// create RedFlag Issues
				planisware.createRedFlagIssue(excelData, testCaseName);
				// Navigate to home Module
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "Issues");
				// validate issue generated
				Boolean test = planisware.verifyIssueIsPresent(excelData, testCaseName);
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to issue tab
				String redFlagRisk = planisware.createRedFlagRisk(excelData, testCaseName, entry.getValue());
				// Navigate to home Module
				planisware.navigateToHomeModule();
				planisware.selectPageSelection(excelData, testCaseName, "Risks");
				Boolean present = planisware.verifyRiskIsPresentInHomeRiskPage(excelData, testCaseName, redFlagRisk);
				Assert.assertTrue(present, testCaseName + " passed successfully.");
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

	// verify all project Types present
	@Test
	public void TC56_AUT_ProjectModule_verifyProjectTypes() throws Exception {
		String testCaseName = "TC56_AUT_ProjectModule_verifyProjectTypes";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		// log in by PJM,PMO,BU Admin
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Verify Project Types
				planiswareAutModule.verifyProjectTypes(excelData, testCaseName);
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				planiswareAutModule.updateModel(excelData, testCaseName);
				planiswareAutModule.verifyUserNoLongerSeeUpdatedModel(excelData, testCaseName);
				planisware.exitProxy(excelData, testCaseName);
			}
			// Login as PAC Approver/RM/Finance/Sponsor/Team Members/Essential Team Member
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID2.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
			rolesID.put(prop.getProperty("SponserTEUsername"), prop.getProperty("SponserTEID"));
			rolesID.put(prop.getProperty("EnhancedTeamMemberUsername"), prop.getProperty("EnhancedTeamMember"));
			for (Map.Entry<String, String> entry2 : rolesID2.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry2.getKey(), entry2.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Verify user unable to create project
				planisware.verifyProjectCanNotBeCreated(excelData, testCaseName);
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

	//  Verify “Action Items” tab: Severity, Completion Date, Calendar Week.
	@Test
	public void TC64_AUT_ProjectModule_ActionItemColumnValidation() throws Exception {
		String testCaseName = "TC64_AUT_ProjectModule_ActionItemColumnValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		// log in by PJM,BU Admin,Program Manager
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate on Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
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
				planisware.createActionItem(entry.getValue(), testCaseName);
				// Add column
				planisware.addColumnsInTable(properties.getProperty("SevertyColumnName"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CompletionDateColumn"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CalenderWeek"), "Title");
				Thread.sleep(3000);
				// Verify Data for severity dropdown
				planiswareAutModule.verifyDropdownValuesForSeverty(excelData, testCaseName);
				// verify completion date
				planiswareAutModule.verifyDateSelectorForCompletionDate(excelData, testCaseName);
				// validate calendar week
				planiswareAutModule.verifyCalenderWeekAutoPopulated();
				// Navigate to PAC Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// select data page
				planisware.selectPageSelection(excelData, testCaseName, "Action Items");
				// Add column
				planisware.addColumnsInTable(properties.getProperty("SevertyColumnName"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CompletionDateColumn"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CalenderWeek"), "Title");
				// Navigate to portfolio Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				Thread.sleep(7000);
				planisware.resetParameters(excelData, testCaseName);
				// Select portfolio from Filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Select specific Portfolio from Portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on self service dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// Navigate to action Item
				planisware.navigateToActionItem(excelData, testCaseName);
				// Add column
				planisware.addColumnsInTable(properties.getProperty("SevertyColumnName"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CompletionDateColumn"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CalenderWeek"), "Title");
				planisware.exitProxy(excelData, testCaseName);
			}
			// only for BU admin and Program Manger
			Map<String, String> rolesID2 = new LinkedHashMap<>();
			rolesID2.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
			rolesID2.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
			for (Map.Entry<String, String> entry2 : rolesID2.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry2.getKey(), entry2.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
				// create new program
				planisware.createNewProgramAndSearch(excelData, testCaseName);
				planisware.clickOnProgramfolderIcon(excelData, testCaseName);
				// select data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to action Item
				planisware.navigateToActionItem(excelData, testCaseName);
				// Add column
				planisware.addColumnsInTable(properties.getProperty("SevertyColumnName"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CompletionDateColumn"), "Title");
				planisware.addColumnsInTable(properties.getProperty("CalenderWeek"), "Title");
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

	// Validate Severity and Completion Date Field values are displayed for AUT in
	// Data tab
	@Test
	public void TC14_PLW_AUT_Project_SeverityCheck() throws Exception {
		String testCaseName = "TC14_PLW_AUT_Project_SeverityCheck";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC14_AUT_Project's Severity and Calendar Validation");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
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
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// In action item - Verify Severity with options
				planiswareAutModule.actionItem_Severity_Dropdown_validation(excelData, testCaseName);
				// In action item - Verify and add Completion Date with Calendar date selection
				planiswareAutModule.CompletionDateField_validation(excelData, testCaseName);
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
	 * In Portfolio module, click on Portfolio Replace Resources page should be
	 * opened withount any error and validating fields inside self service dropdown
	 */
	@Test
	public void TC42_AUT_PortfolioModule_clickOnPortfolioReplaceResources() throws Exception {
		String testCaseName = "TC42_AUT_PortfolioModule_clickOnPortfolioReplaceResources";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("option" + excelData.get("SelectField"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #AUT UAT REQ-238, AUT UAT REQ-110, AUT UAT REQ-122 validating for 2 roles
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Click on Portfolio Reporting module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Select Portfolio from Filter dropdown.
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Select specific Portfolio from Portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on Configured reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// Click on Portfolio Replace Resources page.
				planiswareAutModule.clickOnPortfolioReplaceResources(excelData, testCaseName);
				// Click on self service dropdown
				planisware.selfServiceDropdown(excelData, testCaseName);
				// clicking on Project which is present inside portfolio and validating fields
				planiswareAutModule.clickOnProjectInsideSelfService(excelData, testCaseName);
				// exiting from the role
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

	// In Project module, Validate values in Production Location dropdown.
	// #AUT SPRINT 1- STORY 3, STORY 55
	// Validating using Project Manager Role and BU Admin Role
	@Test
	public void TC05_AUT_ProjectModule_ValidateValueInProductionLocation() throws Exception {
		String testCaseName = "TC05_AUT_ProjectModule_ValidateValueInProductionLocation";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project Number.
				planisware.projectNameSelection();
				// Clicking on Information tab.
				planiswareAutModule.clickOninformationTab(excelData, testCaseName);
				// Clicking on Development Location dropdown.
				planisware.clickOnPlatformNameDropdown(excelData, testCaseName);
				// Validating Production Location value.
				planisware.validateDropdownLocationValue(excelData, testCaseName);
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
	 * In Time card module, Verifying audit certifications work. But here script is
	 * adding values and it is clicking on Documents tab. #AUT SPRINT 2- STORY 19
	 * validating using Project Manager Role
	 */
	@Test
	public void TC71_AUT_TimeCardModule_ToVerifyAUTPermanentobjectinTimecard() throws Exception {
		String testCaseName = "TC71_AUT_TimeCardModule_ToVerifyAUTPermanentobjectinTimecard";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To verify AUT Permanent objects in Timecard Module
				planiswareAutModule.verifyAuditCertificationWork(excelData, testCaseName);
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
	 * AUT UAT- REQ 112 To verify Actual Hours and Actual Hours TimeCard tab in
	 * Portfolio module
	 * 
	 */
	public void TC18_AUTModules_ToVerifyActualHoursTimecardinPortfolio() throws Exception {
		String testCaseName = "TC18__AUTModules_ToVerifyActualHoursTimecardinPortfolio";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// To select Dropdown Value in Portfolio
				planiswareAutModule.selectDropdownValueinPortfolio(excelData, testCaseName, "PortfolioDropdownValue1");
				// To click on SelfService
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Self-Service");
				// To click on Tab in SelfService in Portfolio module
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours");
				// To click on Tab in SelfService in Portfolio module
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours TimeCard");
				// To select Dropdown Value in Portfolio
				planiswareAutModule.selectDropdownValueinPortfolio(excelData, testCaseName, "PortfolioDropdownValue2");
				// To click on SelfService
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Self-Service");
				// To click on Tab in SelfService in Portfolio module
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours");
				// To click on Tab in SelfService in Portfolio module
				planiswareAutModule.clickonTabinSelfService(excelData, testCaseName, "Actual Hours TimeCard");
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
	public void TC23_PLW_AUT_ProposalModule_verifyPmovalueForG0() throws Exception {
		String testCaseName = "TC23_PLW_AUT_ProposalModule_verifyPmovalueForG0";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS EMEA");
				// Navigate to Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Method to validate the PMO value for G0 Gatekeeper
				planisware.verifingElementIsDisplayed("G0 Gatekeeper", "PMO");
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
	public void TC39_AUT_HistoryLogtabshouldremoveFromstagegate() throws Exception {
		String testCaseName = "TC39_AUT_HistoryLogtabshouldremoveFromstagegate";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Validating the Propoasal Creation POP BU fields is displayed
				planisware.validationOfBUFieldInProposalPop("ProposalTC39", "TS EMEA");
				// Navigate to Request page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Method to validate the PMO value for G0 Gatekeeper
				planisware.verifingElementIsDisplayed("G0 Gatekeeper", "PMO");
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
	public void TC21_PLW_AUT_ProposalModule_platformNameValidation() throws Exception {
		String testCaseName = "TC21_PLW_AUT_ProposalModule_platformNameValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		// log in by PMO,BU Admin
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select proposal Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Open project information Tab
				planisware.openprojectInfoTab(excelData, testCaseName);
				// verify platform name DropdownValues
				planiswareAutModule.platformNameDropdownValidation(excelData, testCaseName);
				// close dropdown option
				planiswareAutModule.closeDropdownOptions();
				// close pop up
				planisware.closePopup();
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
				// click on program module icon
				planiswareAutModule.clickOnProgramsIcon(excelData, testCaseName);
				// create new program
				planisware.createNewProgramAndSearch(excelData, testCaseName);
				// insertPlatformName
				planisware.addColumnsInTable("Platform Name", "Number");
				// Open program information Tab
				planisware.openPlatformNameDropdownAndValidateData(excelData, testCaseName);
				// select proposal Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// create proposal
				planisware.createNewProposalandSearch(excelData, testCaseName);
				// insertPlatformName
				planisware.addColumnsInTable("Platform Name", "Number");
				// Open program information Tab
				planisware.openPlatformNameDropdownAndValidateData(excelData, testCaseName);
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

	// verify is a milestone Activity Type is present.
	@Test
	public void TC09_AUT_ProjectModule_VerifyAlltheMilestone() throws Exception {
		planisware = new planisware_reusables(test);
		planiswareAutModule = new planisware_AUT_reusables(test);
		String testCaseName = "TC09_AUT_ProjectModule_VerifyAlltheMilestone";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			properties = planisware.readPropertiesFile();
			// Navigate to Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Select data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigate to Activity Tab
				planisware.navigateToActivityTab();
				// Insert milestone Tab
				planisware.insertMileStone(properties.getProperty("ActivitesPopSearch"));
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
	 * In projects module, create an AUT project. In stage & gate page, craete
	 * deliverables and its dropdowns.Check for the error pop up
	 */
	@Test
	public void TC55_PLW_AUT_Project_VerifyPopUpDisplayed() throws Exception {
		String testCaseName = "TC55_PLW_AUT_Project_VerifyPopUpDisplayed";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// planisware.searchProjectWithProjectNumber();
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Stage & gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Switch on Gate G2
				planiswareGlobalModule.switchOnGateG2();
				// Create Deliverables (For yellow)
				planiswareGlobalModule.createDeliverable("My Deliverable01");
				// Select Delivery Type dropdown
				planiswareAutModule.selectDeliveryTypeDropdown(excelData, testCaseName, "My Deliverable01");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// selecting options value from option dropdown (for yellow)
				planiswareAutModule.selectValueFromOptionDropdown("My Deliverable01",
						"Capacity couldn't meet customer's requirements but there's reliable improvement plan.");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// verify issue pop up is displayed
				planiswareAutModule.verifyIssuePopUpDisplayed();
				// close issue popup
				planisware.closePopup();
				// Create Deliverables (for Red)
				planiswareGlobalModule.createDeliverable("My Deliverable02");
				// Select Delivery Type dropdown
				planiswareAutModule.selectDeliveryTypeDropdown(excelData, testCaseName, "My Deliverable02");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// selecting options value from option dropdown (for Red)
				planiswareAutModule.selectValueFromOptionDropdown("My Deliverable02",
						"There's some materials which couldn't meet mass production's requirements.");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// verify issue pop up is displayed
				planiswareAutModule.verifyIssuePopUpDisplayed();
				// close issue popup
				planisware.closePopup();
				// Create Deliverables (for Green)
				planiswareGlobalModule.createDeliverable("My Deliverable03");
				// Select Delivery Type dropdown
				planiswareAutModule.selectDeliveryTypeDropdown(excelData, testCaseName, "My Deliverable03");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// selecting options value from option dropdown (for Green)
				planiswareAutModule.selectValueFromOptionDropdown("My Deliverable03",
						"Capacity could meet mass production's requirements.");
				// Clicking on Save button
				planiswareGlobalModule.clickOnLandingZoneSaveButton();
				// verify issue pop up is not displayed
				planiswareAutModule.verifyIssuePopUpNotDisplayed();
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
	 * In Portfolio Reporting module, Validate Planned Versus Actual Hours report.
	 * #AUT UAT REQ-1 Validating using PMO role.
	 */
	@Test
	public void TC46_AUT_PortfolioModule_validatePlannedVersusActualHours() throws Exception {
		String testCaseName = "TC46_AUT_PortfolioModule_validatePlannedVersusActualHours";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("option" + excelData.get("SelectField"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Click on Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project Home page
				planisware.clickOnModuleHomePage("Projects");
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// creating activities tab
				planisware.clickOnActivitiesTab();
				// Click on planned hours
				planisware.clickOnPlannedHours();
				// Enter value in planned hours
				planisware.enterPlannedHours(excelData, testCaseName);
				// Navigate to hours and expenditure tab
				planisware.navigateToHoursAndExpenditure();
				// Search current field
				planisware.verifyCurrentData(excelData, testCaseName);
				// Navigate to Portfolio Reporting module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Select Portfolio from Filter dropdown
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Select specific Portfolio from Portfolio dropdown.
				planisware.portfolioDropdown(excelData, testCaseName);
				// Click on Configured reports dropdown.
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// Validate Planned Versus Actual Hours report.
				planisware.validatePlannedVersusActualHours(excelData, testCaseName);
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
	 * In Project module, Validate Action Items page. #AUT UAT - REQ 100 Validating
	 * using PMO, PJM and BU admin role
	 */
	@Test
	public void TC31_AUT_ProjectModule_ValidateActionItems() throws Exception {
		String testCaseName = "TC31_AUT_ProjectModule_ValidateActionItems";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Click on Project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Clicking on Action Items
				planisware.clickOnActionItem(excelData, testCaseName);
				// create action item
				planisware.createActionItem("TE627408", testCaseName);
				// Clicking on HomeModule
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Home");
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "My Actions");
				// Validating Data is present or not
				planisware.isDataPresent(excelData, testCaseName);
				// Exit Proxy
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
	 * In Project module, Validate BU and identifier in Development Location
	 * dropdown and Production location dropdown. #AUT UAT REQ-93, Validating using
	 * PJM and PMO role.
	 */
	@Test
	public void TC48_AUT_ProjectModule_ValidateValuesInDevelopmentLocation() throws Exception {
		String testCaseName = "TC48_AUT_ProjectModule_ValidateValuesInDevelopmentLocation";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on Project Number.
				planisware.projectNameSelection();
				// Clicking on Information tab.
				planiswareAutModule.clickOninformationTab(excelData, testCaseName);
				// Clicking on Development Location dropdown.
				planisware.clickOnDevelopmentLocationDropdown(excelData, testCaseName);
				// Validating BU and Identifier values in Development Location dropdown.
				planiswareAutModule.validateBUAndIdentifier(excelData, testCaseName);
				// close dialog
				planisware.closeDialog(excelData, testCaseName);
				// click on Project folder icon
				planisware.projectFolderSelection();
				// Click on Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Information tab.
				planisware.clickOnInformation(excelData, testCaseName);
				// Validating Production Location dropdown values.
				planisware.clickOnProductionLocationDropdown(excelData, testCaseName);
				// Validating BU and Identifier values in Development Location dropdown.
				planiswareAutModule.validateBUAndIdentifier(excelData, testCaseName);
				// Exit Proxy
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

	// In Project module, after creating actions item check for Functional Area
	// field
	// #AUT SPRINT 1- STORY 11, Validating using PJM and PMO role.
	@Test
	public void TC86_AUT_ProjectModule_CheckFunctionalAreaField() throws Exception {
		String testCaseName = "TC86_AUT_ProjectModule_CheckFunctionalAreaField";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println(excelData.get("ValidateDropdownValue"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "My Actions");
				// Validating column header
				planisware.validateTableValue(excelData, testCaseName);
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Clicking on Action Items
				planisware.clickOnActionItem(excelData, testCaseName);
				// create action item
				planisware.createActionItem(entry.getValue(), testCaseName);
				// Clicking on created action item
				planisware.clickOnCreatedActionItem(excelData, testCaseName);
				// Clicking on Functional Area dropdown
				planisware.clickOnFunctionalAreaDropDown(excelData, testCaseName);
				// Validating available dropdownValue
				planisware.validateDropdownLocationValue(excelData, testCaseName);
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
	 * In Project module after selecting Stage and Gate page and delegate To and
	 * refer that in My My deliverables Page. After Selecting Project module select
	 * any Portfolio and validate and validate result are displayed as per
	 * portfolio. #AUT UAT - REQ - 279, AUT UAT REQ-101 validating using PMO and PJM
	 * role
	 */
	@Test
	public void TC58_AUT_PortfolioModule_validateProject() throws Exception {
		String testCaseName = "TC58_AUT_PortfolioModule_validateProject";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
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
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Clicking on Gate Icon
				planiswareAutModule.clickOnGateIcon(excelData, testCaseName);
				// click on Delegate To
				planiswareAutModule.clickOnDelegateTo(excelData, testCaseName);
				// clicking on Home Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Home");
				// Clicking on My deliverables page
				planisware.selectPageSelection(excelData, testCaseName, "My deliverables");
				// Click on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Click on inside Project Module.
				planisware.portfolioDropdown(excelData, testCaseName);
				// check and apply Project managed by me filter.
				planiswareAutModule.verifyFilteredData(excelData, testCaseName);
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
	 * In Project Module In Properties page add values and check in Request Page.
	 * #AUT UAT - REQ 286 Validating using PJM role.
	 */
	@Test
	public void TC69_AUT_ProjectModule_AddValue() throws Exception {
		String testCaseName = "TC69_AUT_ProjectModule_AddValue";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Selecting Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Information Tab
				planisware.clickOnInformation(excelData, testCaseName);
				// adding data in launch in cost
				planiswareAutModule.addDataInLaunchOnCost(excelData, testCaseName);
				// adding data in launch on quality
				planiswareAutModule.addDataInLaunchOnQuality(excelData, testCaseName);
				// adding data in launch on time
				planiswareAutModule.addDataInLaunchOnTime(excelData, testCaseName);
				// Selecting Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// validating data is present
				planisware.isDataPresent(excelData, testCaseName);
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
	 * In Portfolio Reporting module, Validate Date in Planned Versus Actual Hours,
	 * Replace Resources and Growth Engineering Hours pages. #AUT UAT REQ -235, AUT
	 * UAT REQ -246 Validating using PJM, PMO, BU admin,Resource Manager,
	 * Resource/Project Manager,Finance
	 */
	@Test
	public void TC30_AUT_PortfolioModule_ValidateDate() throws Exception {
		String testCaseName = "TC30_AUT_PortfolioModule_ValidateDate";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ResourceManagerUsername"), prop.getProperty("ResourceManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("FinanceTEUsername"), prop.getProperty("FinanceTEID"));
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio");
				// Selecting Reset option from portfolio Dropdown
				planisware.portfolioFilterDropdown(excelData, testCaseName);
				// Selecting Portfolio
				planisware.portfolioDropdown(excelData, testCaseName);
				// Clicking on configured reports
				planisware.configuredReportsDropdown(excelData, testCaseName);
				// Clicking on Planned Versus Actual Hours
				planisware.validatePlannedVersusActualHours(excelData, testCaseName);
				// Clicking on Growth Engineering hours
				planisware.clickOnGrowthEngineeringHours(excelData, testCaseName);
				// Clicking on Replace Resources
				planisware.clickOnReplaceResources(excelData, testCaseName);
				// Exit Proxy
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

	// In Project Module > Delete the PAC Meeting value in Action Item
	@Test
	public void TC12_PLW_AUT_Project_PACapprovers() throws Exception {
		String testCaseName = "TC12_PLW_AUT_Project_PACapprovers";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC12 PLW AUT Project PACapprovers Validation");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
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
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate Project BaselineTab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Create New Action Item
				planiswareAutModule.newActionItemSource(excelData, testCaseName);
				// In action Item Delete the value with PAC Meeting
				planiswareAutModule.deletePACmeeting(excelData, testCaseName);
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
	public void TC40_AUT_VerifyProjectChangeRequest() throws Exception {
		String testCaseName = "TC40_AUT_VerifyProjectChangeRequest";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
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
				planiswareGlobalModule.clickOnNewChangeRequestButton();
				// create Project change Request
				planiswareGlobalModule.createNewProjectChangeRequest(excelData, testCaseName);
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
	public void TC43_PLW_AUT_VerifyusersshouldbeabletoseetheBUfieldstabwithoutanychange() throws Exception {
		String testCaseName = "TC43_PLW_AUT_VerifyusersshouldbeabletoseetheBUfieldstabwithoutanychange";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS EMEA");
				// Click on Proposal folder icon
				planisware.clickOnProposalfolderIcon();
				// Switching To BU fields tab
				planisware.switchToTab(excelData, testCaseName, "BU Fields");
				// Verify BU Fields
				planiswareAutModule.verifyAllBUFields(excelData, testCaseName);
				// login to PAC Approval
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PACTEUsername"),
						prop.getProperty("PACTEID"));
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
	public void TC85_PLW_AUT_Modules_VerifyGate1AndGate2ApprovedWithoutError() throws Exception {
		String testCaseName = "TC85_PLW_AUT_Modules_VerifyGate1AndGate2ApprovedWithoutError";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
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
				planiswareGlobalModule.clickOnNewChangeRequestButton();
				// create Gate Request change Request
				planisware.createNewRequest("Approve");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// login to PAC Approval
				// Select Proxy user option
				rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
				// Navigate to projects Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// click on project folder Icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Stage & Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Create deliverable
				planisware.createDeliverables(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewChangeRequestButton();
				// create Gate Request change Request
				planisware.createNewRequest("Approve");
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// login to PAC Approval
				// Select Proxy user option
				rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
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
	public void TC79_PLW_AUT_ValidationOfUserAssignmentDetails() throws Exception {
		String testCaseName = "TC79_PLW_AUT_ValidationOfUserAssignmentDetails";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to projects Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// click on project folder Icon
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
	public void TC72_PLW_AUT_VeriftionOfProposalCreationData() throws Exception {
		String testCaseName = "TC72_PLW_AUT_VeriftionOfProposalCreationData";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS EMEA");
				// Click on Proposal Name icon
				planisware.proposalNameSelection();
				// Switching To Information tab
				planisware.switchToTab(excelData, testCaseName, "Information");
				// Filling the information value in the tab
				planisware.enterValueForAttribute("Product Line Name", "J30-Appliance PCB Relays");
				// swtiching to Definition tab
				planisware.switchToTab(excelData, testCaseName, "Definition");
				// filling the sponsor details
				planisware.adddatInputValue("Sponsor", "TE0T0027");
				// Clicking on the Okay button
				planisware.clickOnOKButton();
				// Validating the entered Sponsor value in Tab
				planisware.verifingElementIsDisplayedInTableAfterUpdating("TE0T0027");
				// Validating Information value in tab
				planisware.verifingElementIsDisplayedInTableAfterUpdating("J30-Appliance PCB Relays");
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
	 * In Project module, Validate the PAC value. AUT SPRINT 1- STORY 46 Validating
	 * using PJM, PMO role.
	 * 
	 */
	@Test
	public void TC63_AUT_ProjectModule_ChangePACName() throws Exception {
		String testCaseName = "TC63_AUT_ProjectModule_ChangePACName";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// checking PAC data
				planisware.CheckPACData(excelData, testCaseName);
				// Exit Proxy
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
	 * In Project module, Validate Tile AUT SPRINT 1- STORY 76 Validating using PJM
	 * role. This test case is completed till risk creation after that it belongs to
	 * admin role
	 */
	@Test
	public void TC77_AUT_ProjectModule_VerifyTile() throws Exception {
		String testCaseName = "TC77_AUT_ProjectModule_VerifyTile";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Creating risk
				planisware.createRiskForIssueCreation(excelData, testCaseName);
				// Exit Proxy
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
	 * In projects module, create an AUT project. In stage & gate page, create
	 * request and check the pac authority level editable or not
	 */
	@Test
	public void TC36_PLW_AUT_Modules_PACAuthorityLevel_editable() throws Exception {
		String testCaseName = "TC36_PLW_AUT_Modules_PACAuthorityLevel_editable";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			// Story 273
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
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
				planiswareAutModule.unChecktheCheckBoxesInMandatoryColumnForG1();
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Verify PAC Authority level not editable
				planiswareAutModule.verifyPACAuthoriLevelNotEditableInRequestPage();
				// Clicking on PAC module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Adding the PAC Review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// Verify PAC dropdown Editable
				planiswareAutModule.verifyPACAuthoriLevelEditableInPACModule();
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

	// Verify Product Line names and RDG Names
	@Test
	public void TC73_AUT_ProjectModule_VerifyProductLineNames() throws Exception {
		planisware = new planisware_reusables(test);
		planiswareAutModule = new planisware_AUT_reusables(test);
		String testCaseName = "TC73_AUT_ProjectModule_VerifyProductLineNames";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// click on project folder Icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// navigate to properties Page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// open project information Tab
				planisware.clickOnInformation(excelData, testCaseName);
				// open Product line Name dropdown
				planisware.clickOnProductLineNameDropdown(excelData, testCaseName);
				// Validate product lines Names
				planiswareAutModule.verifyProductLineNames(excelData, testCaseName);
				// exit proxy
				planisware.exitProxy(excelData, testCaseName);
			}
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Story- STORY 56-Vefiry the folder structure for aut project (All template)
	 * Projects module
	 */
	public void TC17_AUTModules_VerifyFolderStructureForAUTProject() throws Exception {
		String testCaseName = "TC17_AUTModules_VerifyFolderStructureForAUTProject";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADTDP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "TDPTemplate1", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADTDP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "TDPTemplate2", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADTDP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "TDPTemplate3", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADADP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "ADPTemplate1", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADADP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "ADPTemplate2", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownADADP(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "ADPTemplate3", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "NPDLiteTemplate", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "NPDType1Template1", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "NPDType1Template2", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "NPDType2Template1", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "NPDType2Template2", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownSusRedesign(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "SustainingRedesign", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownSusProcessImprovement(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "SustainingProcessImp", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// To exit the proxy
				planisware.exitProxy(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownSusTransferofManufacturing(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "SustainingTrMfg", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// select AdvanceDevelopmentTDP
				planisware.selectProjectDropdownSusEndOfLife(excelData, testCaseName);
				planisware.fillingProjectAUT(excelData, testCaseName, "SustainingEOL", "PacDataAUT",
						"SAPProfitCenterAUT");
				// click on project folder
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select document page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// verify folder structure
				planiswareAutModule.verifyFolderStructure(excelData, testCaseName);
				// To exit the proxy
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

	// Check Due date Calendar color logic for Due Date field in Action Item. AUT_13
	@Test
	public void TC13_PLW_AUT_Project_DueDateIndicatorCheck() throws Exception {
		String testCaseName = "TC13_PLW_AUT_Project_DueDateIndicatorCheck";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC13_AUT_Project's Due Date and Color Validation");
		rolesID.put("Resource/Project Manager TE", "TE627408");
		try {
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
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
				// Click on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// planisware_Global.validate DATA Tab(excelData, testCaseName);
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// In action item - Verify and add Due Date with Calendar date selection
				planiswareAutModule.dueDateCalendarDateColorCheck(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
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
	public void TC67_PLW_AUT_Modules_VerifyProjectsGroupedByParentProjectField() throws Exception {
		String testCaseName = "TC67_PLW_AUT_Modules_VerifyProjectsGroupedByParentProjectField";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND2(excelData, testCaseName);
				// adding Parent project field in the view
				planisware.addingHiddenColumnInTable("Parent Project");
				planisware.addingParentProjectInDropdownTable();
				// Exit Proxy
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
	 * To verify that the correct PAC values are displayed when accessing the
	 * "Definition" section of the Project popup for AUT.
	 */
	public void TC62_PLW_AUT_Modules_VerifyPACNameInDefinitionTabOfProjectPopAndPropertiesPage() throws Exception {
		String testCaseName = "TC62_PLW_AUT_Modules_VerifyPACNameInDefinitionTabOfProjectPopAndPropertiesPage";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC62_PLW_AUT_Modules_VerifyPACNameInDefinitionTabOfProjectPopAndPropertiesPage");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Choosing values in Creating a new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Verify PacDropdownOptions
				planiswareAutModule.validatingProjectAUTPACOption(excelData, testCaseName, "TS AMS");
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigating to the Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Verify PacDropdownOptions in Properties page
				planiswareAutModule.validatePACOptionsInPropertiesPage("TS AMS");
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
	 * REQ-219,REQ-209, REQ-207 To verify P&L Values in Projects module
	 * 
	 */
	public void TC41_AUTModules_ToVerifyPandLValues() throws Exception {
		String testCaseName = "TC41_AUTModules_ToVerifyPandLValues";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// To create NPD Lite Project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// For Filling AUT Project
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Planned Expenditures tab
				planisware.clickonTabOptions("Planned Expenditures ");
				// To validate Field in Planned Expenditures
				planiswareAutModule.validateFieldinPlannedExpendituresBeforePandLUpload(excelData, testCaseName);
				// Navigate to P&L page
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// To import P&L in Projects
				planiswareAdmModule.importPandL(excelData, testCaseName);
				// Navigate to Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Planned Expenditures tab
				planisware.clickonTabOptions("Planned Expenditures ");
				// To validate Field in Planned Expenditures
				planiswareAutModule.validateFieldinPlannedExpendituresAfterPandLUpload(excelData, testCaseName);
				// Navigate to P&L page
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// To validate Field in Planned Expenditures
				planiswareAutModule.validateIRRValuesinPandLPage();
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
	 * To verify that the correct PAC values are displayed when accessing the
	 * "Definition" section of the Project popup for AUT.
	 */
	public void TC61_PLW_AUT_Modules_VerifyDefaultPACApprovers() throws Exception {
		String testCaseName = "TC61_PLW_AUT_Modules_VerifyDefaultPACApprovers";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC61_PLW_AUT_Modules_VerifyDefaultPACApprovers");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"),
				prop.getProperty("Resource ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Create Project Using TS AP
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Choosing values in Creating a new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Verify PacDropdownOptions
				planiswareAutModule.validatingProjectAUTPACOption(excelData, testCaseName, "TS AP");
				// Click on GateApprover tab on Project Pop
				planisware.clickOnProjectPopTabOptions("Gate Approvers");
				// verify Default Gate Approvers in Project Pop
				planisware.verifingGateApproverDetailsOfPMOPACValuesInProjectPop();
				// Create Project Using TS EMEA
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Choosing values in Creating a new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Verify PacDropdownOptions
				planiswareAutModule.validatingProjectAUTPACOption(excelData, testCaseName, "TS EMEA");
				// Click on GateApprover tab on Project Pop
				planisware.clickOnProjectPopTabOptions("Gate Approvers");
				// verify Default Gate Approvers in Project Pop
				planisware.verifingGateApproverDetailsOfPMOPACValuesInProjectPop();
				// Create Project Using TS AMS
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Choosing values in Creating a new project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// Verify PacDropdownOptions
				planiswareAutModule.validatingProjectAUTPACOption(excelData, testCaseName, "TS AMS");
				// Click on GateApprover tab on Project Pop
				planisware.clickOnProjectPopTabOptions("Gate Approvers");
				// verify Default Gate Approvers in Project Pop
				planisware.verifingGateApproverDetailsOfPMOPACValuesInProjectPop();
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
	 * In Project module,Verify gatekeeper No Story is mentioned validating using
	 * PJM Role
	 */
	@Test
	public void TC68_AUT_ProjectModule_VerifyGateKeeper() throws Exception {
		String testCaseName = "TC68_AUT_ProjectModule_VerifyGateKeeper";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Exit Proxy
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
	public void TC59_PLW_AUT_ProposalModule_VerifyEarlyEngagement() throws Exception {
		String testCaseName = "TC59_PLW_AUT_ProposalModule_VerifyEarlyEngagement";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS AP");
				// Click on the proposal name
				planisware.proposalNameSelection();
				// Click on the BU fields tab in Proposal pop
				planisware.clickOnProjectPopTabOptions("BU Fields");
				// Method to validate the Early Engagement
				planisware.validatingEarlyEngamentBooleanIsPresentCheckIn();
				// Click on the Proposal
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposal");
				// click on the proposal folder
				planisware.clickOnProposalfolderIcon();
				// Adding the Request page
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

	/*
	 * In Project module,Verify gatekeeper No Story is mentioned validating using
	 * PJM Role
	 */
	@Test
	public void TC66_AUT_Modules_VerifyActionItemStatusIconColor() throws Exception {
		String testCaseName = "TC66_AUT_Modules_VerifyActionItemStatusIconColor";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Action Items");
				// Create New Action Item
				planiswareAutModule.createNewActionItem(excelData, testCaseName);
				// addint he status column
				planisware.addingHiddenColumnInTable("Status");
				// Verify Action Item Status Icon Color for one week
				planisware.validateOneWeekAfterDateStatusColorChange();
				// changing the status to In progress
				planisware.updateActionItemStatusTable("In Progress");
				// changing the status to Logged
				planisware.updateActionItemStatusTable("Logged");
				// changing the status to Not started
				planisware.updateActionItemStatusTable("Not Started");
				// changing the status to Under review
				planisware.updateActionItemStatusTable("Under Review");
				// changing the status to Cancelled
				planisware.updateActionItemStatusTable("Cancelled");
				// changing the status to Closed without resolution
				planisware.updateActionItemStatusTable("Closed without resolution");
				// changing the status to completed
				planisware.updateActionItemStatusTable("Completed");
				// changing the status to on hold
				planisware.updateActionItemStatusTable("On Hold");
				// Method to select the past date
				planisware.selectPastDateForDueDate();
				// changing the status to In progress
				planisware.updateActionItemStatusTable("In Progress");
				// changing the status to Logged
				planisware.updateActionItemStatusTable("Logged");
				// changing the status to Not started
				planisware.updateActionItemStatusTable("Not Started");
				// changing the status to Under review
				planisware.updateActionItemStatusTable("Under Review");
				// changing the status to Cancelled
				planisware.updateActionItemStatusTable("Cancelled");
				// changing the status to Closed without resolution
				planisware.updateActionItemStatusTable("Closed without resolution");
				// changing the status to completed
				planisware.updateActionItemStatusTable("Completed");
				// changing the status to on hold
				planisware.updateActionItemStatusTable("On Hold");
				// Exit Proxy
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
	public void TC49_PLW_AUT_ProposalModule_ExternalLinksShouldHidden() throws Exception {
		String testCaseName = "TC49_PLW_AUT_ProposalModule_ExternalLinksShouldHidden";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS EMEA");
				// Click on Proposal folder icon
				planisware.clickOnProposalfolderIcon();
				// Switching To BU fields tab
				planisware.switchToTab(excelData, testCaseName, "BU Fields");
				// Verify BU Fields
				planiswareAutModule.verifyAllBUFields(excelData, testCaseName);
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
	public void TC44_PLW_AUT_ProposalModule_BUField_Each_Tab_GreyOut() throws Exception {
		String testCaseName = "TC44_PLW_AUT_ProposalModule_BUField_Each_Tab_GreyOut";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS EMEA");
				// Click on Proposal folder icon
				planisware.proposalNameSelection();
				// filling the data in BU fields
				planiswareAutModule.fillingBuFieldDetails();
				// Click on Proposal folder icon
				planisware.clickOnProposalfolderIcon();
				// select the request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// changing the data
				planisware.adddatInputValue("Dataset class",
						"Proposal.Engineering Proposal.Advanced Development.Applied Concept");
				// Changing the Business Status as Active
				planisware.adddatInputValue("Business Status", "Active Proposal");
				// Create PAC request
				planisware.createPACRequestForProposal("Approve");
				// Click on save button
				planisware.clickOnSave();
				// login to PAC Approval
				// Select Proxy user option
				rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Click on Proposal folder icon
				planisware.proposalNameSelection();
				// Click on Definition the Program pop tab
				planisware.clickOnProjectPopTabOptions("Definition");
				// Click on Rights & responsibilities tab
				planisware.clickOnProjectPopTabOptions("Rights & Responsibilities");
				// Click on the Information tab
				planisware.clickOnProjectPopTabOptions("Information");
				// Click on the Gate Approvers tab
				planisware.clickOnProjectPopTabOptions("Gate Approvers");
				// Click on BU fields tab
				planisware.clickOnProjectPopTabOptions("BU Fields");
				// click on the okay button
				planisware.clickOnOk();
				// Navigate to proposal
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Click on Proposal folder icon
				planisware.clickOnProposalfolderIcon();
				// select the Properties page
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Click on Definition the Program pop tab
				planisware.clickOnProjectPopTabOptions("Definition");
				// Click on Rights & responsibilities tab
				planisware.clickOnProjectPopTabOptions("Rights & Responsibilities");
				// Click on the Information tab
				planisware.clickOnProjectPopTabOptions("Information");
				// Click on the Gate Approvers tab
				planisware.clickOnProjectPopTabOptions("Gate Approvers");
				// Click on BU fields tab
				planisware.clickOnProjectPopTabOptions("BU Fields");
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
	 * In Project creation adding column in gantt page
	 * 
	 */
	@Test
	public void TC65_AUT_Modules_VerifyGanttPageColumnsAndEngMilestones() throws Exception {
		String testCaseName = "TC65_AUT_Modules_VerifyGanttPageColumnsAndEngMilestones";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Gantt page
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// Adding the Key Task columns in Gantt page
				planisware.addingHiddenColumnInTable("Key Task");
				// Adding the Stage or Gate columns in Gantt page
				planisware.addingHiddenColumnInTable("Stage or Gate");
				// Adding the Activity Type columns in Gantt page
				planisware.addingHiddenColumnInTable("Activity Type");
				// Clicking on Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// Creating Task
				planisware.createTaskInDataPageActivities("Test");
				// validating the Engineering Milestone
				planisware.checkEngineeringMilestoneIsPresent();
				// Exit Proxy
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
	 * In Project creation date in pac review page
	 */
	@Test
	public void TC54_AUT_Modules_VerifyCreateDateShouldCaptureTheDateWhenProjectIsSubmittedToGate() throws Exception {
		String testCaseName = "TC54_AUT_Modules_VerifyCreateDateShouldCaptureTheDateWhenProjectIsSubmittedToGate";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting Project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Selecting Project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Clicking on PAC Review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// Select the PAC in dropdown
				planisware.clickOnPacDropdownAndSelectPac("TS AP");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// Valiating the Create Date
				planisware.validateCreateDateIsPresentInPACReviewPage();
				// Exit Proxy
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
	public void TC53_PLW_AUT_ValidatingProposalModule_risk_request() throws Exception {
		String testCaseName = "TC53_PLW_AUT_ValidatingProposalModule_risk_request";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// Create Proposal
				planisware.CreateProposal("ProposalTestData", "TS AP");
				// Click on Proposal folder icon
				planisware.clickOnProposalfolderIcon();
				// Switching To Proposal data page
				planisware.selectPageSelection(excelData, testCaseName, "Proposal data");
				// To click on Risks tab
				planisware.clickonTabOptions("Risks");
				// create Risk from issue
				planisware.createRiskForIssueCreation(excelData, testCaseName);
				// Nagivate to Salesforce page
				planisware.selectPageSelection(excelData, testCaseName, "Salesforce");
				// Search for 999 in opportunity number
				planisware.searchForOpportunityNumberInSalesforce("999");
				// nagivate to Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Change the proposal type
				planisware.adddatInputValue("Dataset class",
						"Proposal.Engineering Proposal.Advanced Development.Applied Concept");
				// Changing the Business Status as Active
				planisware.adddatInputValue("Business Status", "Active Proposal");
				// Create PAC request
				planisware.createPACRequestForProposal("Approve");
				// Click on save button
				planisware.clickOnSave();
				// login to PAC Approval
				// Select Proxy user option
				rolesID.put(prop.getProperty("SupportTEUsername"), prop.getProperty("SupportTEID"));
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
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
	 * Navigate to programs module -> Create program-->link Project to program
	 */
	public void TC50_PLW_AUT_Program_ValidatingLinkupOfProjecttoProgram() throws Exception {
		String testCaseName = "TC50_PLW_AUT_Program_ValidatingLinkupOfProjecttoProgram";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(excelData);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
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
				// create and link project to program
				planisware.addProjectProgramPlanningPage("P&L Test");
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
	public void TC26_AUT_Modules_VerifyAvailabilityOfPACAuthorityLevelOptions() throws Exception {
		String testCaseName = "TC26_AUT_Modules_VerifyAvailabilityOfPACAuthorityLevelOptions";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(excelData);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting Project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "PAC");
				// Clicking on PAC Review page
				planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
				// Verify PacDropdownOptions
				planisware.verifyOptions(excelData, testCaseName, "PAC Authority Level");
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
	 * In Project creation date in pac review page
	 */
	@Test
	public void TC47_PLW_AUT_Project_ValidatingRequest_Gate() throws Exception {
		String testCaseName = "TC47_PLW_AUT_Project_ValidatingRequest_Gate";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			properties = planisware.readPropertiesFile();
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting Project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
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
				// Clicking on project folder icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to stage & Gates page
				planisware.selectPageSelection(excelData, testCaseName, "Stages & Gates");
				// click on the Gate Sign Off tab
				planisware.clickonTabOptions(" Gate Sign Off");
				// Click on the diamond for G2
				planisware.clickOnElement("G2");
				// Create Overdue Deliverables
				planiswareGlobalModule.createNewDeliverable(excelData, testCaseName);
				// Exit Proxy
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
	public void TC02_PLW_AUT_Project_VerifyingBUFields() throws Exception {
		String testCaseName = "TC02_PLW_AUT_Project_VerifyingBUFields";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Clicking on project folder icon
				planisware.projectNameSelection();
				// Switching To BU fields tab
				planisware.switchToTab(excelData, testCaseName, "BU Fields");
				// Verify BU Fields
				planiswareAutModule.verifyAllBUFields(excelData, testCaseName);
				// Click on ok button
				planisware.clickOnOk();
				// Story Story No-52 Add BU Field - Roadmap Project
				// adding the roadMap column in table
				planisware.addingHiddenColumnInTable("Roadmap Project");
				// Story No-50 Add field Awarded.
				// Adding Awarded column in table
				planisware.addingHiddenColumnInTable("Awarded");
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

	// Create Proposal in Proposal Module AUT22
	@Test
	public void TC22_PLW_AUT_ProposalCreation() throws Exception {
		String testCaseName = "TC22_PLW_AUT_ProposalCreation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getExcelTestDataDynamic("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		// log in by PMO,BU Admin
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			properties = planisware.readPropertiesFile();
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select proposal Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// select proposal Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// create proposal
				planisware.createNewProposalandSearch(excelData, testCaseName);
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

	// Stage And Gate Project SubType Check in Project Module AUT19
	@Test
	public void TC19_AUTmodule_StageAndGateProjectSubType_Check() throws Exception {
		String testCaseName = "TC19_AUTmodule_StageAndGateProjectSubType_Check";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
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
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Approve the created Gate Request
				planiswareGlobalModule.approveGateRequest();
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// delete Existing Column in Project Dashboard for Project Type and Project
				// SubType
				planiswareGlobalModule.deleteExistingProjectTypeProjectSubtypeColumn(excelData, testCaseName);
				// Clicks on Insert After field in Project Dashboard
				planiswareGlobalModule.insertAfterPACFieldInDashboard(excelData, testCaseName);
				// Adding ProjectType and Project SubType to the Dashboard
				planiswareGlobalModule.projectTypeSubTypeCheckboxSelection(excelData, testCaseName);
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

	// Scoring Input Calculation AUT16
	@Test
	public void TC16_AUTmodule_ScoringInput_Calculation() throws Exception {
		String testCaseName = "TC16_AUTmodule_ScoringInput_Calculation";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select proposal Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Scoring>Scoring input");
				// Scoring Input Calculation
				planiswareAutModule.validateScoringInputUsedForCalculation(excelData, testCaseName);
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

	// Time Card Validation AUT57
	@Test
	// Validate
	public void TC57_AUTmodule_TimeCardValidation() throws Exception {
		String testCaseName = "TC57_AUTmodule_TimeCardValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the Timecard module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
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

	// activities key task selection
	@Test
	public void TC15_AUTmodule_KeyTask_Selection() throws Exception {
		String testCaseName = "TC15_AUTmodule_KeyTask_Selection";
		Map<String, String> rolesID = new LinkedHashMap<>();
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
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
				// Clicks on Insert After field in Project Dashboard
				planiswareGlobalModule.insertAfterNameFieldInDashboard(excelData, testCaseName);
				// Click on Creation Date Checkbox
				planiswareGlobalModule.creationDateCheckboxSelection(excelData, testCaseName);
				// Verify Project Creation Date
				planiswareGlobalModule.projectCreationDateCheck(excelData, testCaseName);
				// Validate Key Task and Select Key Task Checkbox
				planiswareAutModule.validateKeyTaskFieldAndSelectKeyTaskCheckbox(excelData, testCaseName);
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
	 * In Proposals module create proposals and carry details #Phase 2 UAT -REQ 355,
	 * STORY 23 Validating using PJM, PMO, Resource/Project Manager, BU Admin Role
	 */
	@Test
	public void TC24_AUT_ProposalsModule_CreateProposalsAndCarryDetails() throws Exception {
		String testCaseName = "TC24_AUT_ProposalsModule_CreateProposalsAndCarryDetails";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ResourceProjectManagerUsername"), prop.getProperty("ResourceProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// select proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Selecting project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeI
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for AUT project
				planisware.fillingProjectDND(excelData, testCaseName);
				// Selecting proposals module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposals");
				// creating new proposal and searching
				planisware.createNewProposalandSearch(excelData, testCaseName);
				// Selectig Request Page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Exit Proxy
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

	// Project > Stage & Gate page
	@Test
	public void TC28_AUT_ProposalModule_CreateDeliverable_DeliverablePage() throws Exception {
		String testCaseName = "TC28_AUT_ProposalModule_CreateDeliverable_DeliverablePage";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("TC28_AUT_ProposalModule Stage & Gate page Validation ");
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		String deliverable_Type_Val = "Assy. Line test machine MSA";
		String gSO_Option_Val = "PFMEA was released with APIS.";
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			// login as BU Admin
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("BUAdminUsername"),
					prop.getProperty("BUAdminTEID"));
			// Navigate to Project Module Screen
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Find Newly Project Number from dashboard
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			planisware.fillingProjectDND(excelData, testCaseName);
			// Click on project folder icon
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Click on Stage and Gate
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Create New Deliverable
			planiswareGlobalModule.deliverablesCreateNewDeliverableValidateIdentificationDropdown(excelData,
					testCaseName);
			// Switch to S and G deliverable tab
			planiswareAutModule.clickOnsAndgDeliverableTab();
			// method to fill Role, Delegated To, Status
			planiswareAutModule.fillThedataInTheStageAndGateTab(rolesID.get("PMO TE"));
			// click on Ok button
			planisware.clickOnOk();
			// Adding the columns for the projects(S&G) table
			planisware.addColumnsInTable("Deliverable Type", "Role");
			// Adding the columns for the projects(S&G) table
			planisware.addColumnsInTable("GSO Option", "Deliverable Type");
			// Adding the columns for the projects(S&G) table
			planisware.addColumnsInTable("Delegated to", "Option");
//					// click on Ok button
//					planisware.clickOnOk();
			// method to fill value under'Deliverable Type' column
			planiswareAutModule.enterDataInColumn("Deliverable Type", deliverable_Type_Val);
			// method to fill value under'GSO Option' column
			planiswareAutModule.enterDataInColumn("GSO Option", gSO_Option_Val);
			// method to fill value under'Delegated to' column
			planiswareAutModule.enterDataInColumn("Delegated to", rolesID.get("PMO TE"));
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			// login as PMO
			planisware.selectProxyOption(excelData, testCaseName, prop.getProperty("PMOUsername"),
					prop.getProperty("PMOTEID"));
			// Navigate to Home Page
			planisware.planiswareHomePage(excelData, testCaseName);
			// Navigate to My Deliverables
			// planisware.selectPageSelection(excelData, testCaseName, "My Deliverables");
			// filter project Number
			planisware.searchWithProjectNumber(excelData, testCaseName);
			// verifying the data under the column
			planiswareAutModule.verifyTheDataInColumn("GSO Option", gSO_Option_Val);
			// verifying the data under the column
			planiswareAutModule.verifyTheDataInColumn("GSO Status", "Green");
			// Exit proxy
			planisware.exitProxy(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// AUT UAT - REQ-95, REQ-233, REQ-243, REQ 117
	@Test
	public void TC01_PLW_AUT_Project_Verifying_Template_SAPProfitCenter() throws Exception {
		String testCaseName = "TC01_PLW_AUT_Project_Verifying_Template_SAPProfitCenter";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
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

	// Phase 2 UAT -REQ 387, REQ 312, REQ 317, REQ 307, STORY 371, STORY 95, STORY
	// 90, STORY 88, STORY 74, STORY 55, STORY 54, FEAT 53, STORY 23, STORY 24, FEAT
	// 20, STORY 21, REQ-248, STORY-208
//	BU Deployment - REQ 42, REQ 55
	@Test
	public void TC20_PLW_AUT_Proposal_Verifying_CreationofProposal() throws Exception {
		String testCaseName = "TC20_PLW_AUT_Proposal_Verifying_CreationofProposal";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Proposal");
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

	@Override
	@AfterMethod
	public void tearDown(ITestResult result) {
		super.tearDown(result);
	}
}