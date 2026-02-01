package page;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileWriter;
import java.io.IOException;
import org.apache.poi.sl.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileWriter;
import java.io.IOException;
public class CSVLogger {
	public static void logStatusToCSV(String filePath, String projectNumber, String url, String status) {
		try (FileWriter writer = new FileWriter(filePath, true)) {
			String row = String.format("%s,%s,%s\n", projectNumber, url, status);
			writer.append(row);
		} catch (IOException e) {
			System.out.println("Error writing to CSV file: " + e.getMessage());
			e.printStackTrace();
		}
	}
	public static void logStatusToExcel(String filePath, String projectNumber, String url, String status) {
		File file = new File(filePath);
		Workbook workbook;
		org.apache.poi.ss.usermodel.Sheet sheet;
		try {
			if (file.exists()) {
				// Load the existing workbook
				FileInputStream inputStream = new FileInputStream(file);
				workbook = new XSSFWorkbook(inputStream);
				sheet = workbook.getSheetAt(0);
			} else {
				// Create a new workbook and sheet
				workbook = new XSSFWorkbook();
				sheet = workbook.createSheet("Log");
				// Add headers to the sheet
				Row headerRow = sheet.createRow(0);
				headerRow.createCell(0).setCellValue("Project Number");
				headerRow.createCell(1).setCellValue("URL");
				headerRow.createCell(2).setCellValue("Status");
			}
			// Find the next empty row
			int rowCount = sheet.getLastRowNum();
			Row newRow = sheet.createRow(rowCount + 1);
			// Populate the row with data
			newRow.createCell(0).setCellValue(projectNumber);
			newRow.createCell(1).setCellValue(url);
			newRow.createCell(2).setCellValue(status);
			// Write the changes to the file
			FileOutputStream outputStream = new FileOutputStream(file);
			workbook.write(outputStream);
			outputStream.close();
			workbook.close();
			System.out.println("Log added successfully to the Excel file.");
		} catch (IOException e) {
			System.out.println("Error writing to Excel file: " + e.getMessage());
			e.printStackTrace();
		}
	}
	public static void logStatusToExcelUpload(String uploadStatusExcelPath, String fileNameUpdated, String fullPath,
			String status) {
		File file = new File(uploadStatusExcelPath);
		Workbook workbook;
		org.apache.poi.ss.usermodel.Sheet sheet;
		try {
			if (file.exists()) {
				// Load the existing workbook
				FileInputStream inputStream = new FileInputStream(file);
				workbook = new XSSFWorkbook(inputStream);
				sheet = workbook.getSheetAt(0);
			} else {
				// Create a new workbook and sheet
				workbook = new XSSFWorkbook();
				sheet = workbook.createSheet("UploadStatus");
				// Add headers to the sheet
				Row headerRow = sheet.createRow(0);
				headerRow.createCell(0).setCellValue("fileNameUpdated");
				headerRow.createCell(1).setCellValue("fullPath");
				headerRow.createCell(2).setCellValue("Status");
			}
			// Find the next empty row
			int rowCount = sheet.getLastRowNum();
			Row newRow = sheet.createRow(rowCount + 1);
			// Populate the row with data
			newRow.createCell(0).setCellValue(fileNameUpdated);
			newRow.createCell(1).setCellValue(fullPath);
			newRow.createCell(2).setCellValue(status);
			// Write the changes to the file
			FileOutputStream outputStream = new FileOutputStream(file);
			workbook.write(outputStream);
			outputStream.close();
			workbook.close();
			System.out.println("Log added successfully to the Excel file.");
		} catch (IOException e) {
			System.out.println("Error writing to Excel file: " + e.getMessage());
			e.printStackTrace();
		}
	}
}
//public class CSVLogger {
//	public static void logStatusToCSV(String filePath, String projectNumber, String url, String status) throws IOException {
//        // Open the CSV file in append mode
//        FileWriter writer = new FileWriter(filePath, true);
//        CSVWriter csvWriter = new CSVWriter(writer);
//        
//        // Prepare the row data (Project Number, URL, Status)
//        String[] record = {projectNumber, url, status};
//        
//        // Write the record to the CSV file
//        csvWriter.writeNext(record);
//        
//        // Close the CSVWriter
//        csvWriter.close();
//    }
//}