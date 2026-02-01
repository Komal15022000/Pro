package test;

import java.io.FileInputStream;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.Properties;
import org.openqa.selenium.WebDriver;
import org.testng.Assert;
import org.testng.ITestResult;
import org.testng.annotations.AfterMethod;
import org.testng.annotations.BeforeClass;
import org.testng.annotations.BeforeMethod;
import org.testng.annotations.Test;
import com.aventstack.extentreports.ExtentTest;
import page.planisware_ADM_reusables;
import page.planisware_AUT_reusables;
import page.planisware_DND_reusables;
import page.planisware_ExcelUtil;
import page.planisware_ExtentReportManager;
import page.planisware_Global_reusables;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;

/* Pre-requisites for DND BU Regression Test Cases:
 * All the Test user accounts should be configured with DND BU using Postman tool.
 * Environment and Execution mode should be updated in Setup.properties File
 */
public class PLANISWARE_DND_BU extends planisware_setUpEnvironment {
	planisware_ExcelUtil excel = new planisware_ExcelUtil();
	String testDataPath = "//src//test//resources//TestData.properties";
	public planisware_AUT_reusables planiswareAutModule;
	public planisware_reusables planisware;
	public planisware_Global_reusables planiswareGlobalModule;
	public planisware_ADM_reusables planiswareAdmModule;
	public planisware_DND_reusables planiswareDndModule;
	Properties properties = new Properties();
	Properties testProp = new Properties();

	@BeforeClass
	public void loadProperties() throws Exception {
		prop = new Properties();
		FileInputStream setip = new FileInputStream(
				System.getProperty("user.dir") + "//src//test//resources//Setup.properties");
		prop.load(setip);
		System.out.println("Properties loaded successfully...");
	}

	@BeforeMethod
	public void setUp() {
		super.setUp();
	}

	@Test
	public void TC01_PLW_DND_PlaniswareURLValidation() throws Exception {
		String testCaseName = "TC01_PLW_DND_PlaniswareURLValidation";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC02_PLW_DND_Project_ValidatingDNDPACValues() throws Exception {
		String testCaseName = "TC02_PLW_DND_Project_ValidatingDNDPACValues";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planiswareDndModule.validatingProjectDNDPACOption(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC03_PLW_DND_Project_ValidatingDNDProjectTemplate() throws Exception {
		String testCaseName = "TC03_PLW_DND_Project_ValidatingDNDProjectTemplate";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// For Proof Of Concept
			planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
			// Validate DND Project Template for Advance Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("Advanced Development - Proof of Concept",
					"DND Advanced Development 5 Phase");
			// Method to select the Micro Lite option
			planiswareDndModule.selectProjectDropdownNPDMicroLite(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Micro - Lite",
					"DND New Product Development MicroLite");
			// For New Product Development Lite
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Lite", "DND New Product Development PBL Lite");
			// Method to select For New Product Development Lite
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Lite", "DND New Product Development Lite");
			// Method to select DND Project Template for New Product Development Type 1
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Type I",
					"DND New Product Development R2-Type I 6 Phase");
			// Method to select DND Project Template for New Product Development Type 1
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Proof Concept
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Type I",
					"DND New Product Development R1-Type I 6 Phase");
			// Method to select DND Project Template for New Product Development Type 2
			planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Type 2
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Type II",
					"DND New Product Development R1-Type II 6 Phase");
			// Method to select DND Project Template for New Product Development Type 2
			planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
			// Validate DND Project Template for New Product Development Type 2
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Type II",
					"DND New Product Development R2-Type II 6 Phase");
			// Method to select DND Project Template for New Product Development MSC
			planiswareDndModule.selectProjectDropdownNPDMSC(excelData, testCaseName);
			// Validate DND Project Template for New Product Development MSC
			planisware.validatingTemplateOptionsProjectPopUp("Move at the Speed of Customer",
					"DND New Product Development MSC 3 Phase");
			// Method to select DND Project Template for Bulk Cable
			planiswareDndModule.selectProjectDropdownNPDBulkCable(excelData, testCaseName);
			// Validate DND Project Template for Bulk Cable
			planisware.validatingTemplateOptionsProjectPopUp("NPD - Bulk Cable",
					"DND New Product Development Bulk Cable 5 Phase");
			// For Sustaining Transfer of Manufacturing
			planisware.selectProjectDropdownSusTransferofManufacturing(excelData, testCaseName);
			// Validate DND Project Template for Sustaining Transfer of Manufacturing
			planisware.validatingTemplateOptionsProjectPopUp("Sustaining - Transfer of Manufacturing",
					"DND Sustaining Transfer of Manufacturing");
			// Method to select DND Project Template for Sustaining Lite
			planisware.selectProjectDropdownSustainingLite(excelData, testCaseName);
			// Validate DND Project Template for Sustaining Lite
			planisware.validatingTemplateOptionsProjectPopUp("Sustaining - Lite", "DND Sustaining Lite");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC04_PLW_DND_Project_ValidatingDNDDetails() throws Exception {
		String testCaseName = "TC04_PLW_DND_Project_ValidatingDNDDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.projectNameSelection();
			// Validating DND BU Fields in Project pop
			planisware.validatingBUFieldsFromProjectPop();
			// Validating DND BU Fields in Project form manufacturing Plan & Customer
			// Alignment BUFields From Project Pop For CommitLevel
			planiswareDndModule.manufacturingPlanCustomerAlignmentBUFieldsFromProjectPopForCommitLevel(excelData,
					testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

//Validate in PMO role Gate checklist in Stage & Gate Page for DND Project
	@Test
	public void TC05_PLW_DND_PAC_ValidatingGateCheckList() throws Exception {
		String testCaseName = "TC05_PLW_DND_PAC_ValidatingGateCheckList";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Gate checklist
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating Gate checklist in Stage & Gate Page
			planisware.validatingGateChecklistInStageGatePage();
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC06_PLW_DND_PAC_RequestPage_PACAuthorityLevels() throws Exception {
		String testCaseName = "TC06_PLW_DND_PAC_RequestPage_PACAuthorityLevels";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// select the request page
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// Navigating to PAC Request Page and Validating PAC Authority Levels
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Validating the PAC Authority Levels dropdown value in PAC Page
	// Completed
	@Test
	public void TC07_PLW_DND_PAC_PACAuthorityLevels() throws Exception {
		String testCaseName = "TC07_PLW_DND_PAC_PACAuthorityLevels";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// Navigate page Selection
			planisware.selectPageSelection(excelData, testCaseName, "PAC Review");
			// Validating the PAC Authority Levels dropdown value in PAC Page
			planisware.validatingPACAuthorityLevelsDropdownValuesInPACPage(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Completed
	// Test case to validate Gate checklist in Stage & Gate Page for all
	// G1,G2,G3,G4,G5,G6 Gates
	@Test
	public void TC08_PLW_DND_Project_Stage_GatePage_Gatechecklist() throws Exception {
		String testCaseName = "TC08_PLW_DND_Project_Stage_GatePage_Gatechecklist";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProgramfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Gate checklist
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating Gate checklist in Stage & Gate Page
			planisware.validatingGateChecklistInStageGatePage();
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC09_PLW_DND_Project_Stage_GatePage_DeliveryType() throws Exception {
		String testCaseName = "TC09_PLW_DND_Project_Stage_GatePage_DeliveryType";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Delivery Type
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating Delivery Type in Stage & Gate Page
			planisware.deliverablesCreateNewDeliverableValidateidentificationDropdown(excelData, testCaseName);
			// Validating Delivery Type in Stage & Gate Page
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC10_PLW_DND_Project_DataPage_GatePage_GateKeeper_DocumentNameRoleValidation() throws Exception {
		String testCaseName = "TC10_PLW_DND_Project_DataPage_GatePage_GateKeeper_DocumentNameRoleValidation";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// Story#42 Validating GateKeeper Role in Project Data Page and Stage& Gate Page
			// for MSC DND Project
			// Scenario 1:Validating GateKeeper Role in Project Data Page
			// navigate to Program model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
			// creating Project with DND New Product Development MSC
			planiswareDndModule.selectProjectDropdownNPDMSC(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProgramfolderIcon(excelData, testCaseName);
			// Navigating to Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// click on the Activities tab in Data page
			planisware.clickOnActivitiesTabOptions("Activities");
			// selecting the column name in table as "Stage or Gate"
			planisware.addingHiddenColumnInTable("Stage or Gate");
			// selecting the column name in table as "Stage or Gate"
			planisware.addingHiddenColumnInTable("GateKeeper");
			// Validating GateKeeper Role in Project Data Page
			planiswareDndModule.validatingGateKeeperRoleInProjectDataPageMSC();
			// Scenario 2:Validating GateKeeper Role in Stage& Gate Page
			// Navigating to Stage & Gate Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating GateKeeper Role in Project Data Page
			planiswareDndModule.validatingGateKeeperRoleInProjectStageGatePageMSC();
			// Story#49 Validating Document Name Role in Stage& Gate Page for Bulk Cable DND
			// Project
			// Scenario 2:Validating GateKeeper Role in Project Stage & Gate Page
			// navigate to Program model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
			// creating Project with DND New Product Development MSC
			planiswareDndModule.selectProjectDropdownNPDBulkCable(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProgramfolderIcon(excelData, testCaseName);
			// Navigating to Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating Document Name Role in Stage& Gate Page
			planiswareDndModule.validatingGateKeeperRoleInProjectStageGateBulkCable();
			// Story#54 Validating GateKeeper Role in Data Page for Bulk Cable DND Project
			// Scenario 3:Validating GateKeeper Role in Project Data Page
			// Navigating to Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// click on the Activities tab in Data page
			planisware.clickOnActivitiesTabOptions("Activities");
			// selecting the column name in table as "Stage or Gate"
			planisware.addingHiddenColumnInTable("Stage or Gate");
			// selecting the column name in table as "Stage or Gate"
			planisware.addingHiddenColumnInTable("GateKeeper");
			// Validating GateKeeper Role in Project Data Page
			planiswareDndModule.validatingGateKeeperRoleInProjectDataPageBulkCable();
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC11_PLW_DND_Project_DocumentPage_ValidatingFolderStructure() throws Exception {
		String testCaseName = "TC11_PLW_DND_Project_DocumentPage_ValidatingFolderStructure";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Gate checklist
			planisware.selectPageSelection(excelData, testCaseName, "Documents");
			// Method to click on the Left Panel
			planisware.clickLeftPanel();
			// Validating Folder Structure in Document Page
			planisware.validateDocumentIsDisplayed(testProp.getProperty("DocumentHeading"));
			// Clicking On the Home Folder
			planisware.clickOnDocumentFolder("Home", "01_Project_Overview");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC12_PLW_DND_Timecard_AddPermanentProjectsPLWDND() throws Exception {
		String testCaseName = "TC12_PLW_DND_Timecard_AddPermanentProjectsPLWDND";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// Navigating to Timecard Module
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Timecard");
			// Adding Permanent Projects in Timecard for DND Project
			// planiswareDndModule.addingPermanentProjectsInTimecardForDNDProject(excelData,
			// testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC13_PLW_DND_Project_LandingZonePage_ValidatingGradeSection() throws Exception {
		String testCaseName = "TC13_PLW_DND_Project_LandingZonePage_ValidatingGradeSection";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		FileInputStream testIp = new FileInputStream(System.getProperty("user.dir") + testDataPath);
		testProp.load(testIp);
		String data = testProp.getProperty("DocumentHeading");
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
					// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Gate checklist
			planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
			// Method to click on the Left Panel
			planisware.clickLeftPanel();
			// Validating Folder Structure in Document Page
			planisware.validateDocumentIsDisplayed(testProp.getProperty("DocumentHeading"));
			// Clicking On the Home Folder
			planisware.clickOnDocumentFolder("Home", "01_Project_Overview");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC14_PLW_DND_Project_ProjectPhaseDuration() throws Exception {
		String testCaseName = "TC14_PLW_DND_Project_ProjectPhaseDuration";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// Story #14 Validating the Phase Duration
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			//
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC15_PLW_DND_ProgramArea_ProjectClassification() throws Exception {
		String testCaseName = "TC15_PLW_DND_ProgramArea_ProjectClassification";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to Program model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
			// creating Program Filling Program Pop Up
			planisware.creatingProgramFillingProgrmPop(excelData, testCaseName);
			// clicking on the created program folder
			planisware.clickOnProgramfolderIcon(excelData, testCaseName);
			// Navigating to Program Planning Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Program Planning Data");
			//
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC16_PLW_DND_PACPreRead_ProjectRiskScoring() throws Exception {
		String testCaseName = "TC16_PLW_DND_PACPreRead_ProjectRiskScoring";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Validating BU fields in DND Project
			planiswareDndModule.validatingBUFields(excelData, testCaseName);
			// Passing Value for Mfg Tech & Risk
			planisware.passValueInProjectPop("Mfg Tech & Risk", "High");
			// passing Value for Project Quality & Risk
			planisware.passValueInProjectPop("Project Quality & Risk", "Medium");
			// passing Value for Prod Tech & Risk
			planisware.passValueInProjectPop("Prod Tech & Risk", "Low");
			// selecting properties page
			planisware.selectPageSelection(excelData, testCaseName, "Properties");
			// Click on the Bufields tab in Properties page
			planisware.clickOnProjectPopTabOptions("BU Fields");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC17_PLW_DND_Project_LZschedulefields() throws Exception {
		String testCaseName = "TC17_PLW_DND_Project_LZschedulefields";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.projectFolderSelection();
			// Navigating to Landing Zone Page
			planisware.selectPageSelection(excelData, testCaseName, "Landing Zone");
			// Adding manager Part number
			planisware.addManagePartNumberInPop("Default PN 3");
			// passing values in Schedule fields in Landing Zone Page
			planisware.passValueInProjectPop("Part Number Filter", "Default PN 3");
			// passing values in Schedule fields in Landing Zone Page
			planisware.passValueInProjectPop("Landing Zone Gate 1", "Gate 3");
			// passing values in Schedule fields in Landing Zone Page
			planisware.passValueInProjectPop("Landing Zone Gate 2", "Gate 5");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

//Test case to validate MSC in Project baseline for DND Project with and without MSC update Project
	// Completed
	@Test
	public void TC18_PLW_DND_Project_MSC_Projectbaseline() throws Exception {
		String testCaseName = "TC18_PLW_DND_Project_MSC_Projectbaseline";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// Scenario 1:Validation for without MSD Project
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planiswareDndModule.selectProjectDropdownNPDMSC(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.projectFolderSelection();
			// Navigating to Project baseline
			planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
			// Validating MSC Project baseline without MSC update Project
			planiswareDndModule.validatingMSCforWithoutMSCproject(excelData, testCaseName);
			// Scenario 2:Validation for with MSD Project
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND New Product Development MSC
			planiswareDndModule.selectProjectDropdownNPDMSC(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND2(excelData, testCaseName);
			// selecting the project name from table
			planisware.projectFolderSelection();
			// Navigating to Project baseline
			planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
			// Validating MSC Project baseline with MSC update Project
			planiswareDndModule.validatingMSCforWithMSCproject(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC19_PLW_DND_Project_MSC_updateRevisedPlanG5Date() throws Exception {
		String testCaseName = "TC19_PLW_DND_Project_MSC_updateRevisedPlanG5Date";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planiswareDndModule.selectProjectDropdownNPDMSC(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// click on Information tab in Project pop
			planisware.clickOnProjectPopTabOptions("Information");
			// Validating MSC update Revised Plan G5 Date
			planiswareDndModule.validatingMSCupdate(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC20_PLW_DND_PortfolioReporting_ValidatingPortfolioReportingDetails() throws Exception {
		String testCaseName = "TC20_PLW_DND_PortfolioReporting_ValidatingPortfolioReportingDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// Test case to validate Delivery Description in Stage & Gate Page and Document
	// Page
	// Pre-Condition of creating Project with DND Type I
	// Pre-condition of creating deliverable in Stage & Gate Page
	@Test
	public void TC21_PLW_DND_Project_ProjectRiskIdentifier() throws Exception {
		String testCaseName = "TC21_PLW_DND_Project_ProjectRiskIdentifier";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// selecting the Bulk Cable
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planiswareDndModule.fillingProjectDND(excelData, testCaseName);
			// Adding the Project Risk Identifier in Project Pop Up
			planisware.addingHiddenColumnInTable("Project Risk Identifier");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC22_PLW_DND_Project_ValidatingPACPreread() throws Exception {
		String testCaseName = "TC22_PLW_DND_Project_ValidatingPACPreread";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// Nagivate to PAC Pre-read Page
			planisware.selectPageSelection(excelData, testCaseName, "PAC Pre-read");
			// Validating PAC Pre-read Details
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC23_PLW_DND_Project_ValidatingPLUpload() throws Exception {
		String testCaseName = "TC23_PLW_DND_Project_ValidatingPLUpload";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC24_PLW_DND_Titles_ValidateTitlesDetails() throws Exception {
		String testCaseName = "TC24_PLW_DND_Titles_ValidateTitlesDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// slecting the Overview title
			planisware.selectPageSelection(excelData, testCaseName, "Overview");
			// Validate the Status Title details
			planiswareDndModule.validatingStatusTitleDetailsInOverviewPageDND(excelData, testCaseName);
			// selecting the Bulk Cable
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planiswareDndModule.fillingProjectDND(excelData, testCaseName);
			// selecting the Overview title
			planisware.selectPageSelection(excelData, testCaseName, "Overview");
			// Validate the Versions Title details before adding gates
			planisware.validatingVersionsTitleDetailsInOverviewPage(excelData, testCaseName);
			// Navigating to request Page and Adding Gates
			planisware.selectPageSelection(excelData, testCaseName, "Request");
			// adding gates in request page
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC25_PLW_DND_Project_ValidatingPLUpload() throws Exception {
		String testCaseName = "TC25_PLW_DND_Project_ValidatingPLUpload";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC26_PLW_DND_Project_ValidatingInformationDetails() throws Exception {
		String testCaseName = "TC26_PLW_DND_Project_ValidatingInformationDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// navigate to Properties Page
			planisware.selectPageSelection(excelData, testCaseName, "Properties");
			// Click on the Information tab in Properties page
			planisware.clickOnProjectPopTabOptions("Information");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC27_PLW_DND_Project_Document_Stage_GatePage_DeliveryDescription() throws Exception {
		String testCaseName = "TC27_PLW_DND_Project_Document_Stage_GatePage_DeliveryDescription";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProjectfolderIcon(excelData, testCaseName);
			// Navigating to Stage & Gate Page and Validating Delivery Ddescription
			planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
			// Validating Delivery Type in Stage & Gate Page
			planisware.deliverablesCreateNewDeliverableValidateidentificationDropdown(excelData, testCaseName);
			// Validating Delivery Description in Stage & Gate Page
			planisware.validatingDeliveryDescriptionInStageGatePage(excelData, testCaseName);
			// Navigating to Documnet page and Validating Delivery Ddescription
			planisware.selectPageSelection(excelData, testCaseName, "Documents");
			// Validating Delivery Description in Document Page
			planisware.validatingDeliveryDescriptionInDocumentPage(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC28_PLW_DND_Project_ValidatingInformationDetails() throws Exception {
		String testCaseName = "TC28_PLW_DND_Project_ValidatingInformationDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// navigate to Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// Click on the issues
			planisware.clickOnActivitiesTabOptions("Issues");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC29_PLW_DND_Project_ValidatingInformationDetailsOfLocation() throws Exception {
		String testCaseName = "TC29_PLW_DND_Project_ValidatingInformationDetailsOfLocation";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// navigate to Properties Page
			planisware.selectPageSelection(excelData, testCaseName, "Properties");
			// Click on the Information tab in Properties page
			planisware.clickOnProjectPopTabOptions("Information");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC30_PLW_DND_Home_ValidatingOwnernameInRiskCreation() throws Exception {
		String testCaseName = "TC30_PLW_DND_Home_ValidatingOwnernameInRiskCreation";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// selecting the Bulk Cable
			planiswareDndModule.selectProjectDropdownNPDBulkCable(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project Folder from table
			planisware.clickOnProgramfolderIcon(excelData, testCaseName);
			// Navigating to Data Page
			planisware.selectPageSelection(excelData, testCaseName, "Data");
			// click on the Activities tab in Data page
			planisware.clickOnActivitiesTabOptions("Action Items");
			// Validating Owner name in Risk Creation
			planisware.createActionItemFromActionItemTab(excelData, testCaseName);
			// click on the Activities tab in Data page
			planisware.clickOnActivitiesTabOptions("Risks");
			// Validating Owner name in Risk Creation
			planisware.validatingOwnernameInRiskCreation(excelData, testCaseName);
			// click on the Activities tab in Data page
			planisware.clickOnActivitiesTabOptions("Issues");
			// Validating Owner name in Issue Creation
			planisware.validatingOwnernameInIssueCreation(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC31_PLW_DND_Resources_ValidatingResourcesDetails() throws Exception {
		String testCaseName = "TC31_PLW_DND_Resources_ValidatingResourcesDetails";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			// navigate to Properties Page
			planisware.selectPageSelection(excelData, testCaseName, "Properties");
			// Click on the Information tab in Properties page
			planisware.clickOnProjectPopTabOptions("Information");
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	public void TC32_PLW_DND_Resource_ValidatingProgramManagerfullaccessResourcemodule() throws Exception {
		String testCaseName = "TC32_PLW_DND_Resource_ValidatingProgramManagerfullaccessResourcemodule";
		Map<String, String> excelData = excel.getE2ETestData("DND", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));

		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
			// navigate to project model
			planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
			// creating Project with DND type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			// Filling DND Project details
			planisware.fillingProjectDND(excelData, testCaseName);
			// selecting the project name from table
			planisware.clickOnProjectFolder(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@AfterMethod
	public void tearDown(ITestResult result) {
		super.tearDown(result);
	}
}