package test;
import java.io.FileInputStream;
import java.util.Map;
import java.util.Properties;
import org.testng.Assert;
import org.testng.ITestResult;
import org.testng.annotations.AfterMethod;
import org.testng.annotations.BeforeClass;
import org.testng.annotations.BeforeMethod;
import org.testng.annotations.Test;
import com.aventstack.extentreports.ExtentTest;
import page.planisware_ADM_reusables;
import page.planisware_AUT_reusables;
import page.planisware_ExcelUtil;
import page.planisware_ExtentReportManager;
import page.planisware_Global_reusables;
import page.planisware_reusables;
import page.planisware_setUpEnvironment;

/* Testcases in parallel_PLANISWARE.java File  is created based on initial requirements
 * So it will not come under Regression Test cases
 * 
 */
public class parallel_PLANISWARE extends planisware_setUpEnvironment {
	planisware_ExcelUtil excel = new planisware_ExcelUtil();
	public planisware_AUT_reusables planiswareAutModule;
	public planisware_reusables planisware;
	public planisware_Global_reusables planiswareGlobalModule;
	public planisware_ADM_reusables planiswareAdmModule;
	planisware_ExtentReportManager ereport = new planisware_ExtentReportManager();
	ExtentTest test;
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
	public void TC01_PLW_ENBL_15_SQA() throws Exception {
		String testCaseName = "TC01_PLW_ENBL_15_SQA";
		Map<String, String> excelData = excel.getE2ETestData("PLANISWAREDATA", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			planisware.navigateToProjectModel(excelData, testCaseName);
			// for Applied Concept form filling
			planisware.selectProjectDropdownADAppliedConcept(excelData, testCaseName);
			planisware.fillingProjectPopAppliedConcept(excelData, testCaseName);
			// For Exploration Form filling
			planisware.selectProjectDropdownExploration(excelData, testCaseName);
			planisware.fillingProjectPopExploration(excelData, testCaseName);
			// For Proof Of Concept
			planisware.selectProjectDropdownADProofOfConcept(excelData, testCaseName);
			planisware.fillingProjectPopProofOfConcept(excelData, testCaseName);
			// For New Product Development Lite
			planisware.selectProjectDropdownNPDLite(excelData, testCaseName);
			planisware.fillingProjectPopNPDLite(excelData, testCaseName);
			// For New Product Development Type0
			planisware.selectProjectDropdownNPDType0(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For New Product Development Type I
			planisware.selectProjectDropdownNPDTypeI(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For New Product Development Type II
			planisware.selectProjectDropdownNPDTypeII(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Redesign
			planisware.selectProjectDropdownSusRedesign(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Process Improvement
			planisware.selectProjectDropdownSusProcessImprovement(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Transfer of Manufacturing
			planisware.selectProjectDropdownSusTransferofManufacturing(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Tooling Assembly
			planisware.selectProjectDropdownSusTooling(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining supply chain
			planisware.selectProjectDropdownSussupplyChain(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining End Of Life
			planisware.selectProjectDropdownSusEndOfLife(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite Redesign
			planisware.selectProjectDropdownSusLiteRedesign(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite Process Improvment
			planisware.selectProjectDropdownSusLiteProcessImprovement(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite Transfer of Manufacturing
			planisware.selectProjectDropdownSusLiteTransferofManufacturing(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite Tooling Assembly
			planisware.selectProjectDropdownSusLiteTooling(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite supply chain
			planisware.selectProjectDropdownSusLiteSupplyChain(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			// For Sustaining Lite End Of Life
			planisware.selectProjectDropdownSusLiteEndOfLife(excelData, testCaseName);
			planisware.fillingProject(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}
	@Test
	public void TC02_PLW_Story_78_SQA() throws Exception {
		String testCaseName = "TC02_PLW_Story_78_SQA";
		Map<String, String> excelData = excel.getE2ETestData("PLANISWAREDATA", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			planisware.clickOnProjectFolder(excelData, testCaseName);
			planisware.clickOnAddIcon_SelectData(excelData, testCaseName);
			planisware.SelectVersionOption(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}
	@Test
	public void TC03_PLW_Story_77_SQA() throws Exception {
		String testCaseName = "TC03_PLW_Story_77_SQA";
		Map<String, String> excelData = excel.getE2ETestData("PLANISWAREDATA", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			planisware.clickOnProjectFolder(excelData, testCaseName);
			planisware.clickOnAddIcon_SelectData(excelData, testCaseName);
			planisware.SelectVersionOption(excelData, testCaseName);
			System.out.println(testCaseName + "  is flow completed");
			Assert.assertTrue(true, testCaseName + " passed successfully.");
			System.out.println(testCaseName + " flow completed successfully.");
		} catch (Exception e) {
			e.printStackTrace();
			Assert.fail(testCaseName + " encountered an exception: " + e.getMessage());
		}
	}
	@Test
	public void TC04_PLW_Story_77_SQA() throws Exception {
		String testCaseName = "TC02_PLW_Story_78_SQA";
		Map<String, String> excelData = excel.getE2ETestData("PLANISWAREDATA", testCaseName);
		System.out.println(testCaseName + "  is started" + Thread.currentThread().getId());
		try {
			planisware = new planisware_reusables(test);
			planisware.planiswareHomePage(excelData, testCaseName);
			planisware.clickOnProjectFolder(excelData, testCaseName);
			planisware.clickOnAddIcon_SelectData(excelData, testCaseName);
			planisware.SelectVersionOption(excelData, testCaseName);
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