package test;

import java.io.FileInputStream;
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
import page.planisware_ExcelUtil;
import page.planisware_Global_reusables;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;

/* Pre-requisites for ADM BU Regression Test Cases:
 * All the Test user accounts should be configured with ADM BU using Postman tool.
 * Environment and Execution mode should be updated in Setup.properties File
 */
public class PLANISWARE_ADM_BU extends planisware_setUpEnvironment {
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

	@Test
	/*
	 * Story-1 To validate all Templates in Projects
	 * 
	 */
	public void TC01_ADMModules_TovalidateallTemplatesinProjects() throws Exception {
		String testCaseName = "TC01_ADMModules_TovalidateallTemplatesinProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate12", "ADMPACData2");
				// For Advanced Development Applied Concept- Template2
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData2");
				// For Advanced Development ProofOfConcept - Template3
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData2");
				// For New Product Development Lite - Template4
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate4", "ADMPACData2");
				// For Sustaining Redesign- Template5
				planisware.selectProjectDropdownSusRedesign(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate6", "ADMPACData2");
				// For Exploration - Template6
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData2");
				// For New Product Development Type 0 - Template7
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData2");
				// For New Product Development Type I - Template8
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate2", "ADMPACData2");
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

	@Test
	/*
	 * Story-4/ Create Projects with different project types--> Gate approvers
	 * should be added according to PAC
	 */
	public void TC02_ADMModules_TovalidateGateKeepers() throws Exception {
		String testCaseName = "TC02_ADMModules_TovalidateGateKeepers";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM CONN
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM ADPAC
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM INDIA
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role2");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role2");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role2");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM ISG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for WNC EPS
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for Relays
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate GateKeepers in Stage&Gate
				planiswareAdmModule.validateGateKeepersinStageandGate(excelData, testCaseName, "G0Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Scheduling>Gantt");
				// To validate GateKeepers in Gantt
				planiswareAdmModule.validateGateKeepersinGantt(excelData, testCaseName, "Role1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To validate GateKeepers in Data
				planiswareAdmModule.validateGateKeepersinData(excelData, testCaseName, "Role1");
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

	/*
	 * In Project Module,click on Resources tab then click on Properties tab and
	 * Verify all Resource related attributes.
	 */
	@Test
	public void TC03_PLW_ADM_Project_PropertiestabAllResourceVerification() throws Exception {
		String testCaseName = "TC03_PLW_ADM_Project_PropertiestabAllResourceVerification";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC03_ADM_Module_PropertiesTab_allResource_Verification");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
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

	@Test
	/*
	 * STORY-20 Verify that To validate BUField -Roadmap Checkbox in Projects module
	 */
	public void TC04_ADMModules_TovalidateBUFieldRoadmapinProjects() throws Exception {
		String testCaseName = "TC04_ADMModules_TovalidateBUFieldRoadmapinProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMMOG",
						"SAPProfitCenterExADMMOG");
				// To validate BUField in Projects
				planiswareAdmModule.validateRoadMapinBUFields(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMAND",
						"SAPProfitCenterExADMAND");
				// To validate BUField in Projects
				planiswareAdmModule.validateRoadMapinBUFields(excelData, testCaseName);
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

	// In Project Module > Validate Document Folder Structure.ADM_5
	@Test
	public void TC05_PLW_ADM_Project_DefaultDocument_FolderStructure() throws Exception {
		String testCaseName = "TC05_PLW_ADM_Project_DefaultDocument_FolderStructure";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC05_ADMmodule_DefaultDocument_FolderStructure");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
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
				// Navigate to Documents Page
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// Validate Documents Folder Structure
				planiswareAdmModule.validate_Documents_FolderStructure(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// In Project Module > Validate user should see only "Business Status" column
	// but column "State" should be hidden.ADM_6
	@Test
	public void TC06_PLW_ADM_Project_BusinessStatus_StateField_Verification() throws Exception {
		String testCaseName = "TC06_PLW_ADM_Project_BusinessStatus_StateField_Verification";
		Map<String, String> excelData = excel.getExcelTestDataDynamic("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC6_ADM_Project Module Validate Business Status Column");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Validate Business Status Column and State Column in Project Dashboard
				planiswareAdmModule.validateBusinessStatusStateColumns(excelData, testCaseName);
				// Exit proxy
				planisware.exitProxy(excelData, testCaseName);
				System.out.println(testCaseName + "  is flow completed");
				Assert.assertTrue(true, testCaseName + " passed successfully.");
				System.out.println(testCaseName + " flow completed successfully.");
			}
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	// validate product line growth category column is valid
	@Test
	public void TC07_ADM_ProjectModule_ProductLineGrowthCategoryValidation() throws Exception {
		String testCaseName = "TC07_ADM_ProjectModule_ProductLineGrowthCategoryValidation";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Add Columns product Line Growth Category
				planisware.addColumnsInTable(properties.getProperty("productLineGrowthCategory"), "Number");
				// create project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Open Project information Tab
				planisware.openprojectInfoTab(excelData, testCaseName);
				// Select Product line Name
				planisware.addProductLineName(excelData, testCaseName, excelData.get("ProductLineName").trim());
				// verify Product line growth is valid
				planiswareAdmModule.validateProductLineGrowth(properties.getProperty("ExpectedProductLineGrowth"));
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

	// Validate Is it an ASGflag is checked For TechTrend is checked
	@Test
	public void TC08_ADM_ProjectModule_Verify_ASGflagForTechTrend() throws Exception {
		String testCaseName = "TC08_ADM_ProjectModule_Verify_ASGflagForTechTrend";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			properties = planisware.readPropertiesFile();
			// story 38
			// Role - Project Manager TE
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigated to Project Model
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// create project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Open Project information Tab
				planisware.openprojectInfoTab(excelData, testCaseName);
				// Go to Product Line Name Dropdown
				planisware.openProductLineNameDropdown();
				// Add Columns Tech Trend
				planisware.addColumnsInTable(properties.getProperty("TechTrend"), properties.getProperty("Identifier"));
				// select product line Name
				planisware.addProductLineNameForTechTrend(excelData.get("ProductLineName"));
				Thread.sleep(3000);
				// Add column Strategic Alignment to table in project Level
				planisware.addColumnsInTable(properties.getProperty("StrategicAlignment"), "Number");
				Thread.sleep(3000);
				// Add column AFG to table in project Level
				planisware.addColumnsInTable(properties.getProperty("AFG"), "Number");
				// select Strategic Alignment
				planisware.selectStrategicAlignment(excelData.get("StrategicAlignmentValue"));
				Thread.sleep(4000);
				// check AFG Status
				planisware.verifyAFGStatus();
			}
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}

	@Test
	/*
	 * Verify that in the Project > Create new project > Properties > BU Fields,
	 * Verify BU fields columns
	 */
	public void TC09_PLW_ADM_Project_verifyBUFields() throws Exception {
		String testCaseName = "TC09_PLW_ADM_Project_verifyBUFields";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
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
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Click on project name
				planisware.projectNameSelection();
				// Switch to BU Fields tab
				planisware.clickOnBUFields(excelData, testCaseName);
				// Verifying all fields present Under BU Fields Tab
				planiswareAdmModule.verifyBUFieldsColumns(excelData, testCaseName);
				// Asserting the Product landscape dropdown values
				planiswareAdmModule.assertProductLandscapeValues();
				// Asserting the Market dropdown values
				planiswareAdmModule.assertMarketValues();
				// Asserting the Competetive landscape dropdown values
				planiswareAdmModule.assertcompetetiveLandscapeValues();
				// Asserting the Project Type/risk dropdown values
				planiswareAdmModule.assertProjectTypeRiskValues();
				// Closing the popup
				planisware.closePopup();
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

	/*
	 * In Project Module,click on data tab then click on Information tab and Search
	 * for the attribute in Production location.
	 */
	@Test
	public void TC10_ADM_ProjectModule_SearchAttributeInProductionLocation() throws Exception {
		String testCaseName = "TC10_ADM_ProjectModule_SearchAttributeInProductionLocation";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("SupportTeamUsername"), prop.getProperty("SupportTeamTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #ADM Story 1E0- Validating producation location dropdown value for validating
			// for 6 roles
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for ADM project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Properties tab icon.
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Information tab.
				planisware.clickOnInformation(excelData, testCaseName);
				// Validating Production Location dropdown values.
				planisware.clickOnProductionLocationDropdown(excelData, testCaseName);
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
	 * In Project Module,click on data tab then click on Information tab and Search
	 * for the attribute in Development location.
	 */
	@Test
	public void TC11_ADM_ProjectModule_SearchAttributeInDevelopmentLocation() throws Exception {
		String testCaseName = "TC11_ADM_ProjectModule_SearchAttributeInDevelopmentLocation";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		System.out.println("DevelopmentLocationValue to be validated: " + excelData.get("DevelopmentLocationValue"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("SupportTeamUsername"), prop.getProperty("SupportTeamTEID"));
		try {
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			// #ADM Story 10- Validating Devlopment location dropdown value for validating
			// for 6 roles
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Clicking on Project module.
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Project");
				// Selecting project development for TypeII
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				// filling data for ADM project
				planisware.fillingProjectDND(excelData, testCaseName);
				// clicking on project icon
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Clicking on Properties tab icon.
				planisware.selectPageSelection(excelData, testCaseName, "Properties");
				// Clicking on Information tab.
				planisware.clickOnInformation(excelData, testCaseName);
				// Clicking on Development Location dropdown.
				planisware.clickOnDevelopmentLocationDropdown(excelData, testCaseName);
				// Validating Development Location value.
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

	@Test
	public void TC12_ADM_ProjectModule_VerifyProjectPlannedDatesAreInCorrectFormat() throws Exception {
		String testCaseName = "TC12_ADM_ProjectModule_VerifyProjectPlannedDatesAreInCorrectFormat";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC12_ADM_ProjectModule_VerifyProjectPlannedDatesAreInCorrectFormat");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story REQ 90 validation
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// added the Planned start column
				planisware.addingHiddenColumnInTable("Planned start");
				// added the Planned finish column
				planisware.addingHiddenColumnInTable("Planned finish");
				// Validation of the Planned and Actual dates the format should be DD-MMM-YYYY
				planisware.validationOfPlannedActualDate();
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
	 * REQ-51-- Create a Project and navigate to Stage & gate --> Submit a Gate
	 * request
	 */
	public void TC13_ADMModules_TovalidateGateKeepersinStageandGate() throws Exception {
		String testCaseName = "TC13_ADMModules_TovalidateGateKeepersinStageandGate";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template1
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate12", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate Pipeline analysis and GateKeeper in Stage&Gate
				planiswareAdmModule.validatePipelineAnalysisinStageandGate(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Method to create new Gate request
				planiswareAdmModule.createGateRequestinRequestPage(excelData, testCaseName);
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

	// verify the button "Update project with workbook values" at top left toolbar
	@Test
	public void TC14_ADM_ProjectModule_VerifyButtonForUpdatingWorkbook() throws Exception {
		String testCaseName = "TC14_ADM_ProjectModule_VerifyButtonForUpdatingWorkbook";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// create project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Activetab workbooks>P&LPage
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// verify Button is present
				planiswareAdmModule.verifyButtonPresent(properties.getProperty("updateProjectButton"));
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
	 * Verify that in the Project > Data > Activities section, for Gate 6, the
	 * "G6 Gate Review Approved" activity does not have any Planned Start date.
	 */
	public void TC15_PLW_ADM_Project_verifyGate6Verification() throws Exception {
		String testCaseName = "TC15_PLW_ADM_Project_verifyGate6Verification";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC15_PLW_ADM_Project_verifyGate6Verification");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			// story 68
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// Switch to all projects tab
				planisware.clickOnAllProjectsTab();
				// Fetching the planned start date of the project
				String startDate = planiswareAdmModule.fetchStartDateOfProject();
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Adding the Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Navigating to the activities section
				planiswareAdmModule.clickOnActivities();
				// Verifying the planned start date from activities tab
				planiswareAdmModule.verifyPlannedStartDateInActivitiesTab(startDate);
				// Verifying that for Gate 6, the planned start date should be empty
				planiswareAdmModule.verifyGate6PlannedStartDateIsEmpty();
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

	// 16 not available in ADM Module
	@Test
	/*
	 * REQ-77 Create a Project in ADM -->Navigate to Activetab workbooks>P&L -->
	 * Import a Activetab workbooks>P&L file --> Click on Update workbook with
	 * values Verify that To validate Modifiedby and Modifieddate field in
	 * ProjectBaseline
	 */
	public void TC17_ADMModules_TovalidateModifiedbyandModifieddatefieldinProjectBaseline() throws Exception {
		String testCaseName = "TC17_ADMModules_TovalidateModifiedbyandModifieddatefieldinProjectBaseline";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// validate Modifiedby andModifieddate field in ProjectBaseline before upload
				planiswareAdmModule.validateModifiedbyandModifieddatefieldbeforeupload(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>Activetab workbooks>P&L");
				// To import Activetab workbooks>P&L in Projects
				planiswareAdmModule.importPandL(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// To validate Modifiedby andModifieddate field in ProjectBaseline in Projects
				// after Activetab workbooks>P&L upload
				planiswareAdmModule.validateModifiedbyandModifieddatefieldafterupload(excelData, testCaseName);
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

	@Test
	/*
	 * STORY-13 Create Projects with different project types--> Navigate to Stage &
	 * gate --> Based on PAC, PAC approvers should be mapped
	 */
	public void TC18_ADMModules_TovalidatePACapproversforallProjects() throws Exception {
		String testCaseName = "TC18_ADMModules_TovalidatePACapproversforallProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMMOG",
						"SAPProfitCenterExADMMOG");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND ADPAC
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMAND",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND CONN
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDCONN",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND INDIA
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDINDIA",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND ISG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDISG",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND Relays
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDRelays",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND WNC EPS
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDWNCEPS",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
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

	// update workbook and check planned Expenditure is present
	@Test
	public void TC19_ADM_ProjectModule_P_And_L_UpdateWorkbook() throws Exception {
		String testCaseName = "TC19_ADM_ProjectModule_P_And_L_UpdateWorkbook";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planisware = new planisware_reusables(test);
			properties = planisware.readPropertiesFile();
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// select project Module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// create project
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// select Data Page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// Verify Planned expenditure is blank
				planisware.verifyPlannedExpendituresIsNotPresent();
				// select Activetab workbooks>P&L Page
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// update project with workbook
				planisware.UpdateWorkbook(excelData, testCaseName, properties.getProperty("FilePath_ADM19"),
						properties.getProperty("ADM_P_L"));
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// verify planned Expenditure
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

	@Test
	/*
	 * STORY-3/ To validate gate keepers for different project types in Data page
	 * 
	 * 
	 */
	public void TC20_ADMModules_TovalidateGateKeepersinDataPage() throws Exception {
		String testCaseName = "TC20_ADMModules_TovalidateGateKeepersinDataPage";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADAppliedConcept Form filling
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For ADProofOfConcept Form filling
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Lite Form filling
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate4", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersNPDType0inDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD Type0 Form filling
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection4
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeI Form filling
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData3");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData4");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData6");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData5");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For NPD TypeII Form filling
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// add column for GateKeeper
				planisware.addColumnsInTable("Gatekeeper", "Planned start");
				// To validate the Gates
				planiswareAdmModule.validateG1G2G3G4G5G6GateKeepersinDataPage(excelData, testCaseName);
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


	@Test
	/*
	 * Story-38/ To validate Configuration for Project Workflow
	 * 
	 */
	public void TC21_ADMModules_TovalidateConfigurationforProjectWorkflow() throws Exception {
		String testCaseName = "TC21_ADMModules_TovalidateConfigurationforProjectWorkflow";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Method to check module is not present
				planiswareAdmModule.checkmoduleNotPresent(excelData, testCaseName, "Proposal");
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM ADPAC
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData2");
				// validate Business status of the project
				planiswareAdmModule.validateBusinessStatus(excelData, testCaseName, "BusinessStatus1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// validate Phase0 and Gate0 in Data page
				planiswareAdmModule.validatePhaseandGateinDataPage(excelData, testCaseName, "Phase", "Gate");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate Pipeline analysis in Stage&Gate
				planiswareAdmModule.validatePipelineAnalysisinStageandGate(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// To import P&L File
				planiswareAdmModule.importPandL(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData7");
				// validate Business status of the project
				planiswareAdmModule.validateBusinessStatus(excelData, testCaseName, "BusinessStatus1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// validate Phase0 and Gate0 in Data page
				planiswareAdmModule.validatePhaseandGateinDataPage(excelData, testCaseName, "Phase", "Gate");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate Pipeline analysis in Stage&Gate
				planiswareAdmModule.validatePipelineAnalysisinStageandGate(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// To import P&L File
				planiswareAdmModule.importPandL(excelData, testCaseName);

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
	@Test
	/*
	 * Verify that all gates in the Schedule section of the PAC PreRead module are
	 * displayed in the correct order
	 */
	public void TC23_PLW_ADM_Project_verifyAllGates() throws Exception {
		String testCaseName = "TC23_PLW_ADM_Project_verifyAllGates";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story 62- Verify “Business Status” should be set as by default column set for
				// the project homepage and should not see “State” column as by default one.
				// Role - PMO
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Create new project
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Again Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				planiswareAdmModule.verifyBusinessStatusColumnSetByDefault();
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
	 * Verify that the Project PAC PreRead page displays the project name before the
	 * project number. Verify the recommendation value, Resourcetext and Growth
	 * Engineering SAP hours
	 */
	public void TC24_PLW_ADM_Project_verifyProjectNumberAndName() throws Exception {
		String testCaseName = "TC24_PLW_ADM_Project_verifyProjectNumberAndName";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
			// story 38
			// Role - Project Manager TE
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
				// Adding the Pac Preread page
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// user should see the project Name first and Project Number next
				planiswareAdmModule.verifyProjectNameAndNumberOrder(excelData, testCaseName);
				// Adding the Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Clicking on New Gate Request Button
				planiswareGlobalModule.clickOnNewGateRequestButton();
				// Create new Gate Request
				planiswareGlobalModule.createNewGateRequest(excelData, testCaseName);
				// Adding the Pac Preread page
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// Verify Recommendation Notes field
				planiswareAdmModule.verifyRecommendationNotes(excelData, testCaseName);
				// Adding the Project Baseline page
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// Method to verify spelling of resources
				planiswareAdmModule.verifyResourcesSpelling();
				// Method to verify Growth Engineering SAP Hours
				planiswareAdmModule.verifyGrowthEngineeringSAPHours();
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

	@Test
	public void TC25_ADM_ProposalModule_VerifyProposalModuleNotPresent() throws Exception {
		String testCaseName = "TC25_ADM_ProposalModule_VerifyProposalModuleNotPresent";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC25_ADM_ProposalModule_VerifyProposalModuleNotPresent");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		try {
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planisware = new planisware_reusables(test);
			// Navigate to Planisware Home Page.
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Select Proxy user option
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigate to Proposals Module Screen
				planisware.verifyModuleNotPresent("Proposals");
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Find Newly Project Number from dashboard
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planisware.fillingProjectDND(excelData, testCaseName);
				// selecting the project Folder from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate to Data page
				planisware.selectPageSelection(excelData, testCaseName, "Data");
				// To click on Activities tab
				planisware.clickonTabOptions("Activities");
				// added the Planned start column
				planisware.addingHiddenColumnInTable("Stage or Gate");
				// Method to validate the Phase 0 value of table in stare or gate column
				planisware.verifingElementIsDisplayedInTable("Phase 0 ");
				// Method to validate the Phase 0 value of table in stare or gate column
				planisware.verifingElementIsDisplayedInTable("Gate 0 ");
				// Navigate to Stage & Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Navigate to Request page
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Method to create new Gate request
				planiswareAdmModule.createGateRequestinRequestPage(excelData, testCaseName);
				// Navigate to Project Module Screen
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Method to validate Active vaule for Business Unit
				planisware.verifingElementIsDisplayedInTable("Active");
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
	 * REQ-38 To Verify add an activity in Timecard Module
	 */
	public void TC26_ADMModules_ToaddanactivityinTimecard() throws Exception {
		String testCaseName = "TC26_ADMModules_ToaddanactivityinTimecard";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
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
				// To add an activity in Timecard Module
				planiswareAdmModule.addActivityinTimecardmodule(excelData, testCaseName);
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
	 * STORY-12 To Verify ADM Permanent objects in Timecard Module
	 */
	public void TC27_ADMModules_TovalidateADMPermanentObjectsinTimecardModule() throws Exception {
		String testCaseName = "TC27_ADMModules_TovalidatePermanentObjectsinTimecardModule";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("TimeCardUsername"), prop.getProperty("TimeCardTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Time");
				// Navigate to Time card input page
				planisware.selectPageSelection(excelData, testCaseName, "Time cards>Time card input");
				// To select Todays date
				planisware.selecttodaysdateinTimecard(excelData, testCaseName);
				// To validate Business Status Column in Project Module
				planiswareAdmModule.validateADMPermanentObjectsinTimecardModule(excelData, testCaseName);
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

	@Test
	/*
	 * REQ-38/REQ-70/ To validate Project Baseline Modifications and PAC PreRead
	 * Page after creating project
	 * 
	 */
	public void TC28_ADMModules_TovalidateProjectBaselineModifications() throws Exception {
		String testCaseName = "TC28_ADMModules_TovalidateProjectBaselineModifications";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM CONN
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate3", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// Method to validate Project Name and Number ,PAC values in PACPreRead Page
				planiswareAdmModule.validateValuesinPACPreRead(excelData, testCaseName, "ADMPACData1");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Method to create new Gate request
				planiswareAdmModule.createGateRequestinRequestPage(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// Method to validate recommendation notes Field and VarianceField in PAC
				// PreRead
				planiswareAdmModule.validateRecommendationNotesandVarianceField(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// To validate Fields in ProjectBaseline
				planiswareAdmModule.validateFieldsinProjectBaseline(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate3", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// Method to validate Project Name and Number values in PACPreRead Page
				planiswareAdmModule.validateValuesinPACPreRead(excelData, testCaseName, "ADMPACData7");
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Request");
				// Method to create new Gate request
				planiswareAdmModule.createGateRequestinRequestPage(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "PAC PreRead");
				// Method to validate recommendation notes Field andVarianceField in PAC PreRead
				planiswareAdmModule.validateRecommendationNotesandVarianceField(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Project Baseline");
				// To validate Fields in ProjectBaseline
				planiswareAdmModule.validateFieldsinProjectBaseline(excelData, testCaseName);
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
	@Test
	/*
	 * Verify that the column name state is renamed to Business unit.
	 */
	public void TC31_PLW_ADM_Project_verifyColumnNameRenamed() throws Exception {
		String testCaseName = "TC31_PLW_ADM_Project_verifyColumnNameRenamed";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Story 84 - Replace state with Business Status -Home module.
				// Role - Program Manager TE
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Switch to all Project tabs
				planisware.clickOnAllProjectsTab();
				// Verify the column State is renamed to Business Status
				planiswareAdmModule.verifyColumnNameRenamed(excelData, testCaseName);
				// Switch to My projects Tab
				planisware.clickOnMyProjectsTab();
				// Verify the column State is renamed to Business Status
				planiswareAdmModule.verifyColumnNameRenamed(excelData, testCaseName);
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
	 * Verify that the Payback column is displayed.
	 */
	public void TC33_PLW_ADM_Portfolio_verifyPaybackColumn() throws Exception {
		String testCaseName = "TC33_PLW_ADM_Portfolio_verifyPaybackColumn";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		System.out.println("TC33_PLW_ADM_Portfolio_verifyPaybackColumn");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			// Story 75: Payback' field unavailable for Portfolio Reporting 'Project PNL KPI
			// Financials'.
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
				// Adding the P&L page
				planisware.selectPageSelection(excelData, testCaseName, "Activetab workbooks>P&L");
				// Importing P&L sheet
				planiswareAdmModule.importPnL();
				// Navigate to the portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// Navigate to Pnl Kpi Financials
				planiswareAdmModule.clickOnPnlKpiFinancials();
				// select KPI Range from dropdown
				planiswareAdmModule.selectKpiRangeFromDropdown(excelData, testCaseName);
				// select Type from Dropdown
				planiswareAdmModule.selectTypeFromDropdown(excelData, testCaseName);
				// scroll right to see Payback column
				planiswareAdmModule.scrollRightToPaybackColumn();
				// Verify Payback column is displayed
				planiswareAdmModule.verifyPaybackColumn();
				// Navigating to the Home page
				planisware.planiswareHomePage(excelData, testCaseName);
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
	 * Verify that in the Portfolio Reporting module, the "Overdue Deliverables" tab
	 * does not display deliverables that were approved in the past.
	 */
	public void TC34_PLW_ADM_Portfolio_verifyOverdueDeliverables() throws Exception {
		String testCaseName = "TC34_PLW_ADM_Portfolio_verifyOverdueDeliverables";
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareGlobalModule = new planisware_Global_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			planiswareAutModule = new planisware_AUT_reusables(test);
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
				// Adding the stage and Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// Switch to Deliverables tab
				String Tab2 = excelData.get("TabName");
				planisware.switchToTab(excelData, testCaseName, Tab2);
				// Create Overdue Deliverables
				planiswareGlobalModule.createNewDeliverable(excelData, testCaseName);
				// Navigate to the portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// Navigate to Overdue Deliverables
				planiswareGlobalModule.clickOnOverdueDeliverables();
				// Verify user should see the newly created overdue deliverable in the list.
				planiswareAdmModule.verifyOverdueDeliverablesInPortfolioReporting(excelData, testCaseName);
				// planiswareAdmModule.verifyPastDeliverablesNotValidated();
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// Adding the stage and Gate page
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				planiswareAdmModule.openDeliverable(excelData, testCaseName);
				// Approve the deliverable
				planiswareAdmModule.assignDeliverableFromSnGDeliverablesTab(excelData, testCaseName);
				// Navigate to the portfolio module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Portfolio reporting");
				// Click on Overdue Deliverables Escalation
				planiswareAdmModule.clickOnOverdueDeliverablesEscalation();
				// Verify user should see the approved deliverable in the list.
				planiswareAdmModule.verifyOverdueDeliverablesInPortfolioReportingEscalation(excelData, testCaseName);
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

	@Test
	/*
	 * Navigate to programs module -> Create program
	 */
	public void TC35_PLW_ADM_Program_ValidatingProjectAddToProgram() throws Exception {
		String testCaseName = "TC35_PLW_ADM_Program_ValidatingProjectAddToProgram";
		Map<String, String> excelData = excel.getE2ETestData("AUT", testCaseName);
		System.out.println(excelData);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> rolesID = new LinkedHashMap<>();
		System.out.println(testCaseName + "  is started");
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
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
				// click on the program folder
				planisware.clickOnProgramfolderIcon(excelData, testCaseName);
				// Nagivate to Program Planning
				planisware.selectPageSelection(excelData, testCaseName, "Program Planning");
				// To click on Project tab
				planisware.clickonTabOptions("Project");
				// STORY 331 - Please limit the number of Projects that can selected on the
				// Programs Planning Page
				// adding project in Program of Program planning
				planisware.validatingNoneButtonInaddProjectProgramPlanningPage();
				// REQ 169 - Program manager maintain rights and responsibilities
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Programs");
				// click on the program name
				planisware.programNameSelection();
				// clicking on the Rights & responsibilities
				planisware.clickOnProjectPopTabOptions("Rights & responsibilities");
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
	 * Story-38/REQ-96 Pipeline analysis should be displayed in stage & gate
	 * 
	 */
	public void TC48_ADMModules_TovalidatPipelineAnalysisinStageandGate() throws Exception {
		String testCaseName = "TC48_ADMModules_TovalidatPipelineAnalysisinStageandGate";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		rolesID.put(prop.getProperty("BUAdminUsername"), prop.getProperty("BUAdminTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM ADPAC
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate Pipeline analysis in Stage&Gate
				planiswareAdmModule.validatePipelineAnalysisinStageandGate(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData7");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Stage & Gate");
				// To validate Pipeline analysis in Stage&Gate
				planiswareAdmModule.validatePipelineAnalysisinStageandGate(excelData, testCaseName);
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

	@Test
	/*
	 * Story-13/REQ-95 Create Projects with different project types--> Gate
	 * approvers should be added according to PAC
	 */
	public void TC49_ADMModules_TovalidatePACapproversinGateapproversforallProjects() throws Exception {
		String testCaseName = "TC49_ADMModules_TovalidatePACapproversinGateapproversforallProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMMOG",
						"SAPProfitCenterExADMMOG");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND ADPAC
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMAND",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND CONN
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDCONN",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND INDIA
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDINDIA",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND ISG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDISG",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND Relays
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDRelays",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
				// For Exploration Form filling for ADM AND WNC EPS
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMANDWNCEPS",
						"SAPProfitCenterExADMAND");
				// To validate PACApprover in GateApprovers
				planiswareAdmModule.validatePACApproverinGateApprovers(excelData, testCaseName);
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

	@Test
	/*
	 * Story-30/REQ-94 Verify that To validate BUField -General Market Checkbox in
	 * Projects module
	 */
	public void TC50_ADMModules_TovalidateBUFieldGeneralMarketinProjects() throws Exception {
		String testCaseName = "TC50_ADMModules_TovalidateBUFieldGeneralMarketinProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling for ADM MOG
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMMOG",
						"SAPProfitCenterExADMMOG");
				// To validate BUField in Projects
				planiswareAdmModule.validategeneralMarketinBUFields(excelData, testCaseName);
				// For Exploration Form filling for ADM AND
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMAND",
						"SAPProfitCenterExADMAND");
				// To validate BUField in Projects
				planiswareAdmModule.validategeneralMarketinBUFields(excelData, testCaseName);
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

	@Test
	/*
	 * Story-23/REQ-93 Verify that To validate BUField -Future Program Potential
	 * Field in Projects module
	 */
	public void TC51_ADMModules_TovalidateBUFieldFutureProgramPotentialinProjects() throws Exception {
		String testCaseName = "TC51_ADMModules_TovalidateBUFieldFutureProgramPotentialinProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		rolesID.put(prop.getProperty("PMOUsername"), prop.getProperty("PMOTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADM(excelData, testCaseName, "PACdataExADMMOG",
						"SAPProfitCenterExADMMOG");
				// To validate BUField in Projects
				planiswareAdmModule.validateFutureProgramPotentialinBUFields(excelData, testCaseName);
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

	@Test
	/*
	 * REQ-71/REQ-92 To validate Business Status Column in Project Module by PMO
	 * role
	 */
	public void TC52_ADMModules_ToBusinessStatusColumninProjects() throws Exception {
		String testCaseName = "TC52_ADMModules_ToBusinessStatusColumninProjects";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProjectManagerUsername"), prop.getProperty("ProjectManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigate to home module
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// To validate Business Status Column in Project Module
				planiswareAdmModule.validateBusinessStatusColumn(excelData, testCaseName);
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

	@Test
	/*
	 * Story-9/REQ-91 Create Projects with different types of templates--> To
	 * validate AD&M Document Folder structure in Documents
	 */
	public void TC53_ADMModules_TovalidateADMDocumentFolderStructureinDocuments() throws Exception {
		String testCaseName = "TC53_ADMModules_TovalidateADMDocumentFolderStructureinDocuments";
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		Map<String, String> excelData = excel.getE2ETestData("ADM", testCaseName);
		Map<String, String> rolesID = new LinkedHashMap<>();
		rolesID.put(prop.getProperty("ProgramManagerUsername"), prop.getProperty("ProgramManagerTEID"));
		try {
			planisware = new planisware_reusables(test);
			planiswareAdmModule = new planisware_ADM_reusables(test);
			// Navigating to the Home page
			planisware.planiswareHomePage(excelData, testCaseName);
			for (Map.Entry<String, String> entry : rolesID.entrySet()) {
				// Selecting proxy as Project Manager
				planisware.selectProxyOption(excelData, testCaseName, entry.getKey(), entry.getValue());
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling - Template1
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type I- Template2
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate2", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type II- Template3
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate3", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Lite - Template4
				planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate4", "ADMPACData1");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type I- Template5
				planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate5", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Sustaining Redesign - Template6
				planisware.selectProjectDropdownSusRedesign(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate6", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Exploration Form filling - Template7
				planisware.selectProjectDropdownExploration(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate1", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type II - Template8
				planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate7", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Advanced Development AppliedConcept - Template9
				planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate8", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For Advanced Development ProofOfConcept - Template10
				planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate9", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template11
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate10", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template12
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate11", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
				// Navigating to the project module
				planisware.moduleIconSelectionNew(excelData, testCaseName, "Projects");
				// For New Product Development Type 0 - Template13
				planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
				planiswareAdmModule.fillingProjectADMTemplates(excelData, testCaseName, "ADMTemplate12", "ADMPACData2");
				// selecting the project name from table
				planisware.clickOnProjectfolderIcon(excelData, testCaseName);
				// Navigate page Selection
				planisware.selectPageSelection(excelData, testCaseName, "Collaboration>Documents");
				// validate Folder structure in Documents page
				planiswareAdmModule.validateADMFolderStructureinDocuments(excelData, testCaseName);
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

	@Override
	@AfterMethod
	public void tearDown(ITestResult result) {
		super.tearDown(result);
	}
}
