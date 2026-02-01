package page;
import com.aventstack.extentreports.ExtentReports;
import com.aventstack.extentreports.reporter.ExtentSparkReporter;
import com.aventstack.extentreports.reporter.configuration.Theme;
public class planisware_ExtentReportManager {
	private static ExtentReports extent;
	public synchronized static ExtentReports getInstance() {
		if (extent == null) {
			extent = new ExtentReports();
			// -----------------------
			// HTML REPORT (file 1)
			// -----------------------
			ExtentSparkReporter html = new ExtentSparkReporter("target/ExtentReport.html");
			html.config().setTheme(Theme.DARK);
			html.config().setDocumentTitle("Planisware Automation HTML Report");
			html.config().setReportName("Planisware HTML Execution Report");
			// -----------------------
			// SPARK REPORT (file 2)
			// -----------------------
			ExtentSparkReporter spark = new ExtentSparkReporter("target/Spark.html");
			spark.config().setTheme(Theme.STANDARD);
			spark.config().setDocumentTitle("Planisware Spark Report");
			spark.config().setReportName("Planisware Spark Execution Report");
			// Attach BOTH reporters
			extent.attachReporter(html, spark);
		}
		return extent;
	}
}