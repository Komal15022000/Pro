package page;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.Set;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.io.FileHandler;
public class planisware_ExcelUtil {
	private static final String extension = ".xlsx";
	public static final Path testData = Paths.get("src/test/resources/PLANISWARE_testdata" + extension);
	public static final String EXCEL_FILE_LOCATION = testData.toString();
	private static Workbook workbook;
	private static Sheet sheet;
	private static Row row;
	private static Cell cell;
	private static FileInputStream fis;
	public static void clearWorkBookObjects() {
		try {
			fis.close();
			workbook.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}
	public static void loadExcel(String sheetName) {
		File file = new File(EXCEL_FILE_LOCATION);
		try {
			fis = new FileInputStream(file);
			workbook = WorkbookFactory.create(fis);
			sheet = workbook.getSheet(sheetName);
		} catch (FileNotFoundException e) {
			e.printStackTrace();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}
	public synchronized Map<String, String> getE2ETestData(String sheetName, String testScriptTitle) {
		String columnName, testScriptName, columnValue;
		Map<String, String> dataMap = new HashMap<>();
		try {
			loadExcel(sheetName);
			for (int i = 1; i <= sheet.getLastRowNum(); i++) {
				row = sheet.getRow(i);
				cell = row.getCell(0);
				cell.setCellType(CellType.STRING);
				testScriptName = cell.getStringCellValue();
				if (testScriptName.contains(testScriptTitle)) {
					for (int j = 1; j < row.getLastCellNum(); j++) {
						row = sheet.getRow(0);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnName = cell.getStringCellValue();
						row = sheet.getRow(i);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnValue = cell.getStringCellValue();
						dataMap.put(columnName, columnValue);
					}
					break;
				}
			}
		} catch (Exception e) {
		} finally {
			clearWorkBookObjects();
		}
		return dataMap;
	}
	public Map<String, String> getCurrentDate(String sheetName, String Departure_date) {
		String columnName, testScriptName, columnValue;
		Map<String, String> dataMap = new HashMap<>();
		try {
			loadExcel(sheetName);
			for (int i = 1; i <= sheet.getLastRowNum(); i++) {
				row = sheet.getRow(i);
				cell = row.getCell(0);
				cell.setCellType(CellType.STRING);
				testScriptName = cell.getStringCellValue();
				if (testScriptName.equalsIgnoreCase(Departure_date)) {
					for (int j = 1; j < row.getLastCellNum(); j++) {
						row = sheet.getRow(0);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnName = cell.getStringCellValue();
						row = sheet.getRow(i);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnValue = cell.getStringCellValue();
						dataMap.put(columnName, columnValue);
					}
					break;
				}
			}
		} catch (Exception e) {
		} finally {
			clearWorkBookObjects();
		}
		return dataMap;
	}
	public static Map<String, String> getTestData(String sheetName, String testScriptTitle) {
		String columnName, testScriptName, columnValue;
		Map<String, String> dataMap = new HashMap<>();
		try {
			loadExcel(sheetName);
			for (int i = 1; i <= sheet.getLastRowNum(); i++) {
				row = sheet.getRow(i);
				cell = row.getCell(0);
				cell.setCellType(CellType.STRING);
				testScriptName = cell.getStringCellValue();
				if (testScriptName.equalsIgnoreCase(testScriptTitle)) {
					for (int j = 1; j < row.getLastCellNum(); j++) {
						row = sheet.getRow(0);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnName = cell.getStringCellValue();
						row = sheet.getRow(i);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnValue = cell.getStringCellValue();
						dataMap.put(columnName, columnValue);
					}
					break;
				}
			}
		} catch (Exception e) {
		} finally {
			clearWorkBookObjects();
		}
		return dataMap;
	}
	public String getCityName(String cityCode, String sheetName) {
		String cityCodeFromExcel, cityNameFromExcel = null;
		try {
			loadExcel(sheetName);
			for (int i = 0; i <= sheet.getLastRowNum(); i++) {
				row = sheet.getRow(i + 1);
				cell = row.getCell(1);
				cell.setCellType(CellType.STRING);
				cityCodeFromExcel = cell.getStringCellValue();
				if (cityCodeFromExcel.equalsIgnoreCase(cityCode)) {
					row = sheet.getRow(i + 1);
					cell = row.getCell(2);
					cell.setCellType(CellType.STRING);
					cityNameFromExcel = cell.getStringCellValue();
					break;
				}
			}
		} catch (Exception e) {
		} finally {
			clearWorkBookObjects();
		}
		return cityNameFromExcel;
	}
	// Used for Online Merch Store and Park reservations
	public static void loadOMSAndPRSExcel(String sheetName) {
		File file = new File("src/test/resources/AppData/OMS.xlsx");
		// File file = new File("src/test/resources/AppData/PRS_DataProvider.xlsx");
		try {
			fis = new FileInputStream(file);
			workbook = WorkbookFactory.create(fis);
			sheet = workbook.getSheet(sheetName);
		} catch (FileNotFoundException e) {
			e.printStackTrace();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}
	// Used for Online Merch Store and Park reservations
	public HashMap<String, HashMap<String, String>> getE2ETestDataParameters(String sheetName) {
		String columnName, executionStatus, columnValue;
		HashMap<String, HashMap<String, String>> testDataHashMap = new HashMap<String, HashMap<String, String>>();
		try {
			loadOMSAndPRSExcel(sheetName);
			// Col 1 = TC_ID, Col 2 = TC_Name, Col 3 = Execution_Status, test data >> col 4
			// onwards
			for (int i = 1; i <= sheet.getLastRowNum(); i++) {
				row = sheet.getRow(i);
				cell = row.getCell(2, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK); // Execution_Status
				cell.setCellType(CellType.STRING);
				executionStatus = cell.getStringCellValue();
				if (executionStatus.equalsIgnoreCase("YES")) {
					HashMap<String, String> dataHashMap = new HashMap<>();
					for (int j = 0; j < row.getLastCellNum(); j++) {
						row = sheet.getRow(0);
						cell = row.getCell(j);
						cell.setCellType(CellType.STRING);
						columnName = cell.getStringCellValue();
						row = sheet.getRow(i);
						cell = row.getCell(j, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
						cell.setCellType(CellType.STRING);
						columnValue = cell.getStringCellValue();
						dataHashMap.put(columnName, columnValue);
					}
					testDataHashMap.put(row.getCell(0).getStringCellValue(), dataHashMap);
				}
			}
		} catch (Exception e) {
			System.out.println("Reading Data from Excel failed");
		} finally {
			clearWorkBookObjects();
		}
		return testDataHashMap;
	}
	// Used for Online Merch Store and Park reservations
	public void writeDataInExcel(HashMap<String, HashMap<String, String>> testResultsHashMap, String sheetName,
			String filePath) {
		Set<String> eachTestCase = testResultsHashMap.keySet();
		try {
			loadOMSAndPRSExcel(sheetName);
			for (String strEachTestCase : eachTestCase) {
				HashMap<String, String> dataHashMap = testResultsHashMap.get(strEachTestCase);
				String columnName;
				int columnNo;
				for (columnNo = 1; columnNo < row.getLastCellNum(); columnNo++) { // As first column contains TC_ID we
																					// are iterating from next column
					row = sheet.getRow(0);
					cell = row.getCell(columnNo);
					cell.setCellType(CellType.STRING);
					columnName = cell.getStringCellValue();
					Set<String> columnNames = dataHashMap.keySet();
					for (String strEachColumnName : columnNames) {
						if (columnName.equalsIgnoreCase(strEachColumnName)) {
							String tcID = strEachTestCase.replace("TC_", "").trim();
							row = sheet.getRow(Integer.parseInt(tcID));
							cell = row.getCell(columnNo, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
							cell.setCellType(CellType.STRING);
							cell.setCellValue(dataHashMap.get(strEachColumnName));
						}
					}
				}
			}
		} catch (Exception e) {
			System.out.println("Writing Data in Excel failed");
		} finally {
			try {
				FileOutputStream fos = new FileOutputStream(new File(filePath + extension));
				workbook.write(fos);
				clearWorkBookObjects();
				fos.close();
			} catch (IOException e) {
				e.printStackTrace();
			}
		}
	}
	public static String captureScreenshot(WebDriver driver, String screenshotName) {
		String dateName = new SimpleDateFormat("yyyyMMddhhmmss").format(new Date());
		TakesScreenshot ts = (TakesScreenshot) driver;
		File source = ts.getScreenshotAs(OutputType.FILE);
		String destination = System.getProperty("user.dir") + "/Screenshots/" + screenshotName + dateName + ".png";
		File finalDestination = new File(destination);
		try {
			FileHandler.copy(source, finalDestination);
		} catch (IOException e) {
			e.printStackTrace();
		}
		return destination;
	}
	public static List<Object[]> getDataFromAllSheets(String filePath) throws IOException {
		FileInputStream fileInputStream = new FileInputStream(filePath);
		Workbook workbook = new XSSFWorkbook(fileInputStream);
		List<Object[]> data = new ArrayList<>();
		for (Sheet sheet : workbook) {
			String sheetName = sheet.getSheetName();
			Iterator<Row> rowIterator = sheet.iterator();
			while (rowIterator.hasNext()) {
				Row row = rowIterator.next();
				if (row.getRowNum() == 0) {
					continue; // Skip header row
				}
				int cellCount = row.getLastCellNum();
				Object[] rowData = new Object[cellCount + 2]; // +2 for sheet name and test case name
				rowData[0] = sheetName; // first element is the sheet name
				rowData[1] = row.getCell(0).getStringCellValue(); // second element is the test case name
				for (int i = 1; i < cellCount; i++) {
					rowData[i + 1] = getCellValue(row.getCell(i));
				}
				data.add(rowData);
			}
		}
		workbook.close();
		return data;
	}
	private static Object getCellValue(Cell cell) {
		if (cell == null) {
			return "";
		}
		switch (cell.getCellType()) {
		case STRING:
			return cell.getStringCellValue();
		case NUMERIC:
			if (DateUtil.isCellDateFormatted(cell)) {
				return cell.getDateCellValue();
			} else {
				return cell.getNumericCellValue();
			}
		case BOOLEAN:
			return cell.getBooleanCellValue();
		case FORMULA:
			return cell.getCellFormula();
		default:
			return "";
		}
	}
	public synchronized Map<String, String> getExcelTestDataDynamic(String sheetName, String testScriptTitle) {
		Map<String, String> dataMap = new HashMap<>();
		try {
			loadExcel(sheetName);
			Row headerRow = sheet.getRow(0); // Header row always at index 0
			for (int i = 1; i <= sheet.getLastRowNum(); i++) {
				Row dataRow = sheet.getRow(i);
				if (dataRow == null)
					continue;
				Cell testCaseCell = dataRow.getCell(0);
				if (testCaseCell == null)
					continue;
				testCaseCell.setCellType(CellType.STRING);
				String testScriptName = testCaseCell.getStringCellValue().trim();
				if (testScriptName.equalsIgnoreCase(testScriptTitle)) {
					for (int j = 1; j < headerRow.getLastCellNum(); j++) {
						Cell headerCell = headerRow.getCell(j);
						if (headerCell == null)
							continue;
						headerCell.setCellType(CellType.STRING);
						String columnName = headerCell.getStringCellValue().trim();
						Cell valueCell = dataRow.getCell(j);
						String columnValue = "";
						if (valueCell != null) {
							valueCell.setCellType(CellType.STRING);
							columnValue = valueCell.getStringCellValue().trim();
						}
						dataMap.put(columnName, columnValue);
					}
					break; // stop after finding the matching test case
				}
			}
		} catch (Exception e) {
			e.printStackTrace();
		} finally {
			clearWorkBookObjects();
		}
		return dataMap;
	}
}