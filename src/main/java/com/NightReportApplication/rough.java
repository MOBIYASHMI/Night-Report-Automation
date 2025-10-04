package com.NightReportApplication;

import io.github.bonigarcia.wdm.WebDriverManager;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.Console;
import java.io.FileOutputStream;
import java.time.LocalDate;
import java.time.LocalTime;
import java.time.ZoneId;
import java.time.ZonedDateTime;
import java.time.format.DateTimeFormatter;
import java.util.Date;
import java.util.List;
import java.util.Locale;
import java.util.Map;

//@Component
public class rough implements CommandLineRunner {
    // Deadlines for each product (HH:mm format)
    private static final Map<String, String> PRODUCT_DEADLINES = Map.of(
            "TOI BANGALORE", "00:00",
            "TOI Hubli UPCOUNTRY", "23:15",
            "TOI Mangalore", "23:15",
            "TOI Mysore", "23:15",
            "ET BANGALORE", "00:00",
            "ET CHENNAI", "22:30",
            "ET HYDERABAD", "23:00",
            "ET COCHIN", "21:30",
            "VK BANGALORE MIRROR", "22:45"
    );

    // Only required products
    private static final List<String> REQUIRED_PRODUCTS = List.of(
            "TOI BANGALORE", "TOI Hubli UPCOUNTRY", "TOI Mangalore", "TOI Mysore",
            "ET BANGALORE", "ET CHENNAI", "ET HYDERABAD", "ET COCHIN",
            "VK BANGALORE MIRROR"
    );

    @Override
    public void run(String... args) throws Exception {
        WebDriverManager.chromedriver().setup();
        WebDriver driver=new ChromeDriver();

        // create Excel workbook and sheet
        Workbook workbook=new XSSFWorkbook();
        Sheet sheet=workbook.createSheet("Night Report");

        String[] headers={
                "Publications","Schedule LPR","Actual LPR","Pgn",
                "Pgs After LPRS", "Delay","Reason for Delay/remarks"
        };

        Row headerRow=sheet.createRow(0);
        for (int i=0;i<headers.length;i++){
            headerRow.createCell(i).setCellValue(headers[i]);
        }
        int rowNum=1;

        try{
            driver.get("https://bits.timesofindia.com");

            WebDriverWait wait = new WebDriverWait(driver, java.time.Duration.ofSeconds(150));

            Console console = System.console();
            String username;
            String password;

            if (console != null) {
                username = console.readLine("Enter Username: ");
                char[] pwdArray = console.readPassword("Enter Password: ");
                password = new String(pwdArray);
            } else {
                // fallback if running in IDE (System.console() may return null)
                java.util.Scanner sc = new java.util.Scanner(System.in);
                System.out.print("Enter Username: ");
                username = sc.nextLine();
                System.out.print("Enter Password: ");
                password = sc.nextLine();
            }

            WebElement userId=wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("userid")));
            userId.sendKeys(username);
            WebElement passwordField=wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("passwd")));
            passwordField.sendKeys(password);
            WebElement signIn=wait.until(ExpectedConditions.visibilityOfElementLocated(By.tagName("button")));
            signIn.click();

            wait.until(ExpectedConditions.presenceOfElementLocated(By.id("sel_prd")));

            Select editionSelect=new Select(driver.findElement(By.id("sel_prd")));
//            DateTimeFormatter timeFormatter = DateTimeFormatter.ofPattern("EEE, dd MMM yyyy HH:mm:ss z", Locale.ENGLISH);
//            DateTimeFormatter outFormatter = DateTimeFormatter.ofPattern("HH:mm");

            List<WebElement> editions=editionSelect.getOptions();

            for (WebElement option: editions){
                String editionName=option.getText().trim();
                if(!REQUIRED_PRODUCTS.contains(editionName)) continue;

                editionSelect.selectByVisibleText(editionName);

                try{
                    WebElement latestCheckbox=driver.findElement(By.cssSelector("div.icheckbox_md"));

                    String classValue=latestCheckbox.getAttribute("class");
                    if(!classValue.contains("checked")){
                        latestCheckbox.click();
                    }
                }catch (Exception ignored){
                }

                // --- Loop through Books (MP, PP2, …) ---
                WebElement dropdown = wait.until(ExpectedConditions.elementToBeClickable(By.id("select2-sel_zone-container")));
                dropdown.click();

                WebElement mpOption = wait.until(
                        ExpectedConditions.elementToBeClickable(
                                By.xpath("//ul[@id='select2-sel_zone-results']/li[normalize-space(text())='MP']")
                        )
                );
                mpOption.click();

                // Scrape MP data
                scrapeTable(driver, wait, sheet, rowNum++, editionName, "Book 1");


                // --- Now check if PP2 exists ---
                dropdown = wait.until(ExpectedConditions.elementToBeClickable(By.id("select2-sel_zone-container")));
                dropdown.click();

                List<WebElement> pp2Elements = driver.findElements(By.xpath("//ul[@id='select2-sel_zone-results']/li[normalize-space(text())='PP2']"));
                if (!pp2Elements.isEmpty()) {
                    WebElement pp2Option = pp2Elements.get(0);
                    pp2Option.click();

                    // Scrape PP2 data
                    scrapeTable(driver, wait, sheet, rowNum++, editionName, "Book 2");
                }


            }

            for (int i=0;i<headers.length;i++){
                sheet.autoSizeColumn(i);
            }

            try(FileOutputStream fileOut=new FileOutputStream("NightReport.xlsx")){
                workbook.write(fileOut);
            }

            workbook.close();

            System.out.println("✅ Night Report generated: NightReport.xlsx");

        } catch (Exception e) {
            e.printStackTrace();
        }finally {
            driver.quit();
        }
    }

    // Parse deadline into ZonedDateTime (auto decide previous_day or same_day)
    private ZonedDateTime parseDeadline(String timeStr) {
        LocalTime localTime = LocalTime.parse(timeStr);

        // Define a threshold (e.g., 03:00 → anything before that is same_day)
        LocalTime threshold = LocalTime.of(3, 0);

        LocalDate baseDate;
//        String dayType;
        if (localTime.isBefore(threshold)) {
            baseDate = LocalDate.now(); // same day
//            dayType="same_day";
        } else {
            baseDate = LocalDate.now().minusDays(1); // previous day
//            dayType="previous_day";
        }

        return ZonedDateTime.of(baseDate, localTime, ZoneId.of("Asia/Kolkata"));
    }

    // Extract page number from filename (assuming format like: "_28_")
    private int extractPageNumber(String fileName) {
        try {
            String[] parts = fileName.split("_");
            return Integer.parseInt(parts[3]);
        } catch (Exception ignored) {
        }
        return -1;
    }

    private void scrapeTable(WebDriver driver, WebDriverWait wait, Sheet sheet, int rowNum,
                             String editionName, String bookName) throws Exception {
        // Ensure "Latest" is checked
        try {
            WebElement latestCheckbox = driver.findElement(By.cssSelector("div.icheckbox_md"));
            if (!latestCheckbox.getAttribute("class").contains("checked")) {
                latestCheckbox.click();
            }
        } catch (Exception ignored) {}

        // Click Search
        WebElement searchButton = driver.findElement(By.id("btn_search"));
        searchButton.click();

        wait.until(ExpectedConditions.presenceOfElementLocated(By.id("tbl_rpt")));
        Thread.sleep(2000);

        WebElement table = driver.findElement(By.id("tbl_rpt"));
        List<WebElement> rows = table.findElements(By.cssSelector("tbody tr"));

        if (rows.size() == 0 || rows.get(0).getText().contains("No Data Found")) {
            System.out.println("No data for " + editionName + " " + bookName);
            return;
        }

        int totalPages = rows.size();
        String lastFileTimeStr = "";
        int lastPageNum = -1;
        int pagesAfterDeadline = 0;

        ZonedDateTime deadlineTime = parseDeadline(PRODUCT_DEADLINES.get(editionName));

        DateTimeFormatter timeFormatter = DateTimeFormatter.ofPattern("EEE, dd MMM yyyy HH:mm:ss z", Locale.ENGLISH);
        DateTimeFormatter outFormatter = DateTimeFormatter.ofPattern("HH:mm");

        for (int i = 0; i < rows.size(); i++) {
            List<WebElement> cols = rows.get(i).findElements(By.tagName("td"));
            if (cols.size() >= 3) {
                String fileName = cols.get(1).getText().trim();
                String timeStr = cols.get(2).getText().trim();

                ZonedDateTime pageTime = ZonedDateTime.parse(timeStr, timeFormatter);
                pageTime = pageTime.withSecond(0);
                String pageTimeStr = pageTime.format(outFormatter);
                int pageNumber = extractPageNumber(fileName);

                if (i == 0) { // first row = last page
                    lastFileTimeStr = pageTimeStr;
                    lastPageNum = pageNumber;
                }

                if (pageTime.isAfter(deadlineTime)) {
                    pagesAfterDeadline++;
                }
            }
        }

        long delayMinutes = 0;
        if (!lastFileTimeStr.isEmpty()) {
            ZonedDateTime lastPageTime = ZonedDateTime.of(deadlineTime.toLocalDate(),
                    LocalTime.parse(lastFileTimeStr), ZoneId.of("Asia/Kolkata"));
            delayMinutes = java.time.Duration.between(deadlineTime, lastPageTime).toMinutes();
        }

        Row row = sheet.createRow(rowNum);
        row.createCell(0).setCellValue(editionName + " " + bookName);
        row.createCell(1).setCellValue(deadlineTime.toLocalTime().format(outFormatter));
        row.createCell(2).setCellValue(lastFileTimeStr);
        row.createCell(3).setCellValue(totalPages);
        row.createCell(4).setCellValue(pagesAfterDeadline);
        row.createCell(5).setCellValue(delayMinutes);
        row.createCell(6).setCellValue("Edit delay; page(" + lastPageNum + ") released last");
    }

}
//
//package com.NightReportApplication;
//
//import io.github.bonigarcia.wdm.WebDriverManager;
//import org.openqa.selenium.By;
//import org.openqa.selenium.WebDriver;
//import org.openqa.selenium.WebElement;
//import org.openqa.selenium.chrome.ChromeDriver;
//import org.openqa.selenium.support.ui.ExpectedConditions;
//import org.openqa.selenium.support.ui.Select;
//import org.openqa.selenium.support.ui.WebDriverWait;
//import org.springframework.boot.CommandLineRunner;
//import org.springframework.stereotype.Component;
//import org.apache.poi.ss.usermodel.*;
//        import org.apache.poi.xssf.usermodel.XSSFWorkbook;
//
//import java.io.Console;
//import java.io.FileOutputStream;
//import java.time.LocalDate;
//import java.time.LocalTime;
//import java.time.ZoneId;
//import java.time.ZonedDateTime;
//import java.time.format.DateTimeFormatter;
//import java.util.Date;
//import java.util.List;
//import java.util.Locale;
//import java.util.Map;
//
//@Component
//public class SeleniumScraper implements CommandLineRunner {
//    // Deadlines for each product (HH:mm format)
//    private static final Map<String, String> PRODUCT_DEADLINES = Map.of(
//            "TOI BANGALORE", "00:00",
//            "TOI Hubli UPCOUNTRY", "23:15",
//            "TOI Mangalore", "23:15",
//            "TOI Mysore", "23:15",
//            "ET BANGALORE", "00:00",
//            "ET CHENNAI", "22:30",
//            "ET HYDERABAD", "23:00",
//            "ET COCHIN", "21:30",
//            "VK BANGALORE MIRROR", "22:45"
//    );
//
//    // Only required products
//    private static final List<String> REQUIRED_PRODUCTS = List.of(
//            "TOI BANGALORE", "TOI Hubli UPCOUNTRY", "TOI Mangalore", "TOI Mysore",
//            "ET BANGALORE", "ET CHENNAI", "ET HYDERABAD", "ET COCHIN",
//            "VK BANGALORE MIRROR"
//    );
//
//
//
//    @Override
//    public void run(String... args) throws Exception {
//        WebDriverManager.chromedriver().setup();
//        WebDriver driver=new ChromeDriver();
//
//        // create Excel workbook and sheet
//        Workbook workbook=new XSSFWorkbook();
//        Sheet sheet=workbook.createSheet("Night Report");
//
//        String[] headers={
//                "Publications","Schedule LPR","Actual LPR","Pgn",
//                "Pgs After LPRS", "Delay","Reason for Delay/remarks"
//        };
//
//        Row headerRow=sheet.createRow(0);
//        for (int i=0;i<headers.length;i++){
//            headerRow.createCell(i).setCellValue(headers[i]);
//        }
//        int rowNum=1;
//
//        try{
//            driver.get("https://bits.timesofindia.com");
//
//            WebDriverWait wait = new WebDriverWait(driver, java.time.Duration.ofSeconds(150));
//
//            Console console = System.console();
//            String username;
//            String password;
//
//            if (console != null) {
//                username = console.readLine("Enter Username: ");
//                char[] pwdArray = console.readPassword("Enter Password: ");
//                password = new String(pwdArray);
//            } else {
//                // fallback if running in IDE (System.console() may return null)
//                java.util.Scanner sc = new java.util.Scanner(System.in);
//                System.out.print("Enter Username: ");
//                username = sc.nextLine();
//                System.out.print("Enter Password: ");
//                password = sc.nextLine();
//            }
//
//            WebElement userId=wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("userid")));
//            userId.sendKeys(username);
//            WebElement passwordField=wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("passwd")));
//            passwordField.sendKeys(password);
//            WebElement signIn=wait.until(ExpectedConditions.visibilityOfElementLocated(By.tagName("button")));
//            signIn.click();
//
//            wait.until(ExpectedConditions.presenceOfElementLocated(By.id("sel_prd")));
//
//            Select editionSelect=new Select(driver.findElement(By.id("sel_prd")));
//            DateTimeFormatter timeFormatter = DateTimeFormatter.ofPattern("EEE, dd MMM yyyy HH:mm:ss z", Locale.ENGLISH);
//            DateTimeFormatter outFormatter = DateTimeFormatter.ofPattern("HH:mm");
//
//            List<WebElement> editions=editionSelect.getOptions();
//
//            for (WebElement option: editions){
//                String editionName=option.getText().trim();
//                if(!REQUIRED_PRODUCTS.contains(editionName)) continue;
//
//                editionSelect.selectByVisibleText(editionName);
//
//                try{
//                    WebElement latestCheckbox=driver.findElement(By.cssSelector("div.icheckbox_md"));
//
//                    String classValue=latestCheckbox.getAttribute("class");
//                    if(!classValue.contains("checked")){
//                        latestCheckbox.click();
//                    }
//                }catch (Exception ignored){
//                }
//
//                WebElement searchButton=driver.findElement(By.id("btn_search"));
//                searchButton.click();
//
//                wait.until(ExpectedConditions.presenceOfElementLocated(By.id("tbl_rpt")));
//                Thread.sleep(2000);
//
//                WebElement table=driver.findElement(By.id("tbl_rpt"));
//                List<WebElement> rows=table.findElements(By.cssSelector("tbody tr"));
//
//                int totalPages=rows.size();
//                String lastFileTimeStr="";
//                int lastPageNum=-1;
//                int pagesAfterDeadline=0;
//
//                ZonedDateTime deadlineTime=parseDeadline(PRODUCT_DEADLINES.get(editionName));
//
//                for (int i = 0; i < rows.size(); i++) {
//                    List<WebElement> cols = rows.get(i).findElements(By.tagName("td"));
//                    if (cols.size() >= 3) {
//                        String fileName = cols.get(1).getText().trim();
//                        String timeStr = cols.get(2).getText().trim();
//
//                        ZonedDateTime pageTime = ZonedDateTime.parse(timeStr, timeFormatter);
//
//                        if(pageTime.getSecond() >30){
//                            pageTime=pageTime.plusMinutes(1).withSecond(0);
//                        }else{
//                            pageTime=pageTime.withSecond(0);
//                        }
//
//                        String pageTimeStr=pageTime.format(outFormatter);
//                        int pageNumber=extractPageNumber(fileName);
//
//
//                        if (i == 0) { // First row is latest page
//                            lastFileTimeStr = pageTimeStr;
//                            lastPageNum = pageNumber;
//                        }
//
//                        if (pageTime.isAfter(deadlineTime)) {
//                            pagesAfterDeadline++;
//                        }
//                    }
//                }
//                long delayMinutes=0;
//                if(!lastFileTimeStr.isEmpty()){
//                    ZonedDateTime lastPageTime = ZonedDateTime.of(deadlineTime.toLocalDate(),
//                            LocalTime.parse(lastFileTimeStr),ZoneId.of("Asia/Kolkata"));
//                    delayMinutes = java.time.Duration.between(deadlineTime,lastPageTime).toMinutes();
//                }
//
//                Row row=sheet.createRow(rowNum++);
//                row.createCell(0).setCellValue(editionName);
//                row.createCell(1).setCellValue(deadlineTime.toLocalTime().format(outFormatter));
//                row.createCell(2).setCellValue(lastFileTimeStr);
//                row.createCell(3).setCellValue(totalPages);
//                row.createCell(4).setCellValue(pagesAfterDeadline);
//                row.createCell(5).setCellValue(delayMinutes);
//                row.createCell(6).setCellValue("Edit delay; page("+lastPageNum+") released last");
//
//            }
//
//            for (int i=0;i<headers.length;i++){
//                sheet.autoSizeColumn(i);
//            }
//
//            try(FileOutputStream fileOut=new FileOutputStream("NightReport.xlsx")){
//                workbook.write(fileOut);
//            }
//
//            workbook.close();
//
//            System.out.println("✅ Night Report generated: NightReport.xlsx");
//
//        } catch (Exception e) {
//            e.printStackTrace();
//        }finally {
//            driver.quit();
//        }
//    }
//
//    // Parse deadline into ZonedDateTime (auto decide previous_day or same_day)
//    private ZonedDateTime parseDeadline(String timeStr) {
//        LocalTime localTime = LocalTime.parse(timeStr);
//
//        // Define a threshold (e.g., 03:00 → anything before that is same_day)
//        LocalTime threshold = LocalTime.of(3, 0);
//
//        LocalDate baseDate;
////        String dayType;
//        if (localTime.isBefore(threshold)) {
//            baseDate = LocalDate.now(); // same day
////            dayType="same_day";
//        } else {
//            baseDate = LocalDate.now().minusDays(1); // previous day
////            dayType="previous_day";
//        }
//
//        return ZonedDateTime.of(baseDate, localTime, ZoneId.of("Asia/Kolkata"));
//    }
//
//    // Extract page number from filename (assuming format like: "_28_")
//    private int extractPageNumber(String fileName) {
//        try {
//            String[] parts = fileName.split("_");
//            return Integer.parseInt(parts[3]);
//        } catch (Exception ignored) {
//        }
//        return -1;
//    }
//}





