package com.NightReportApplication;

import io.github.bonigarcia.wdm.WebDriverManager;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.Console;
import java.io.FileOutputStream;
import java.time.*;
import java.time.format.DateTimeFormatter;
import java.util.*;

@Component
public class SeleniumScraper implements CommandLineRunner {

    private static final Map<String,String> SATURDAY_PRODUCT_DEADLINES=Map.of(
            "TOI BANGALORE", "00:00",
            "TOI Hubli UPCOUNTRY", "23:15",
            "TOI Mangalore", "23:15",
            "TOI Mysore", "23:15",
            "ET BANGALORE", "23:00",
            "ET CHENNAI", "21:00",
            "ET HYDERABAD", "21:00",
            "VK BANGALORE MIRROR", "22:45"
    );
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

    private static final DateTimeFormatter TIME_FORMATTER=
            DateTimeFormatter.ofPattern("EEE, dd MMM yyyy HH:mm:ss z", Locale.ENGLISH);
    private static final DateTimeFormatter OUT_FORMATTER =
            DateTimeFormatter.ofPattern("HH:mm");

    private WebDriver driver;
    private WebDriverWait wait;


    @Override
    public void run(String... args) throws Exception {
        WebDriverManager.chromedriver().setup();
        driver=new ChromeDriver();
        wait=new WebDriverWait(driver, Duration.ofSeconds(120));

        // create Excel workbook and sheet
        Workbook workbook=new XSSFWorkbook();
        Sheet sheet=workbook.createSheet("Night Report");
        createHeader(sheet);

        int rowNum=1;

        try{
            login();
            goToLprsReport();

            Select editionSelect=new Select(driver.findElement(By.id("sel_prd")));
            List<WebElement> editions=editionSelect.getOptions();

            for(WebElement option:editions){
                String editionName=option.getText().trim();
                if(!REQUIRED_PRODUCTS.contains(editionName)) continue;

                System.out.println("Processing: "+editionName);

                editionSelect.selectByVisibleText(editionName);
                applyLatestCheckBox();
                driver.findElement(By.id("btn_search")).click();

                wait.until(ExpectedConditions.presenceOfElementLocated(By.id("tbl_rpt")));
                Thread.sleep(1500);

                EditionReport report=extractEditionReport(editionName);
                writeReportRow(sheet,rowNum++,report);
            }

            autosizeColumns(sheet);

            try (FileOutputStream fileOut=new FileOutputStream(LocalDate.now()+"_NightReport.xlsx")){
                workbook.write(fileOut);
            }
            workbook.close();
            System.out.println(" Night report generated");
        }catch(Exception e){
            e.printStackTrace();
        }
        finally {
            driver.quit();
        }


    }

    private void login(){
        driver.get("https://bits.timesofindia.com");

        String username,password;
        Scanner sc=new Scanner(System.in);
        System.out.println("Enter username: ");
        username=sc.nextLine();
        System.out.println("Enter password: ");
        password=sc.nextLine();

        driver.findElement(By.id("userid")).sendKeys(username);
        driver.findElement(By.id("passwd")).sendKeys(password);
        driver.findElement(By.tagName("button")).click();

        wait.until(ExpectedConditions.presenceOfElementLocated(By.id("sel_prd")));

    }

    private void goToLprsReport() {
        // Step 1: Hover on sidebar container
        WebElement sidebarContainer = wait.until(
                ExpectedConditions.presenceOfElementLocated(By.xpath("//body[contains(@class,'sidebar_slim')]"))
        );

        Actions actions = new Actions(driver);
        actions.moveToElement(sidebarContainer).perform();

        // Step 2: Wait for sidebar to become active
        wait.until(ExpectedConditions.attributeContains(
                By.xpath("//body"),
                "class",
                "sidebar_slim_active"
        ));

        // Step 3: Hover/click Reports menu
        WebElement reportsMenu = wait.until(
                ExpectedConditions.elementToBeClickable(
                        By.xpath("//li[contains(@class,'submenu_trigger')]//span[text()='Reports']")
                )
        );
        actions.moveToElement(reportsMenu).perform();
        reportsMenu.click();

        // Step 4: Click LPRS Report
        WebElement lprsLink = wait.until(
                ExpectedConditions.elementToBeClickable(
                        By.xpath("//a[contains(@href,'page_report.html') and contains(text(),'LPRS Report')]")
                )
        );
        lprsLink.click();
    }


    private void applyLatestCheckBox(){
        try {
            WebElement latestCheckBox=driver.findElement(By.cssSelector("div.icheckbox_md"));
            if (!latestCheckBox.getAttribute("class").contains("checked")){
                latestCheckBox.click();
            }
        } catch (Exception ignored) {
            System.out.println("error in checkbox");
        }
    }

    private EditionReport extractEditionReport(String editionName){
        WebElement table=driver.findElement(By.id("tbl_rpt"));
        List<WebElement> rows=table.findElements(By.cssSelector("tbody tr"));

        int totalPages=rows.size();
        int pagesAfterDeadline=0;
        LocalDateTime lastPageTime=null;
        String lastFileTimeStr="";
        int lastPageNum=-1;
        String remarks;

        LocalDateTime deadLine=parseDeadline(editionName);

        for(int i=0;i<rows.size();i++){
            List<WebElement> cols=rows.get(i).findElements(By.tagName("td"));
            if(cols.size()<3) continue;

            String fileName=cols.get(1).getText().trim();
            String timeStr=cols.get(2).getText().trim();

            LocalDateTime pageTime=parsePageTime(timeStr);

//            ZonedDateTime pageTime=parsePageTime(timeStr,deadLineTime);
//            pageTime=roundSeconds(pageTime);

            if(i==0){
                lastPageTime=pageTime;
                lastFileTimeStr=pageTime.toLocalTime().format(OUT_FORMATTER);
                lastPageNum=extractPageNumber(fileName);
            }

            if(pageTime.isAfter(deadLine)){
                pagesAfterDeadline++;
            }
        }

        long delayMinutes=0;
        if(lastPageTime!=null){
            delayMinutes=Duration.between(deadLine,lastPageTime).toMinutes();
        }

        if(delayMinutes<=0){
            remarks="No delay; page " +lastPageNum + "() released last";
        }else{
            remarks="Edit delay; page " +lastPageNum + "() released last";
        }

        return new EditionReport(
                editionName,
                deadLine.toLocalTime().format(OUT_FORMATTER),
                lastFileTimeStr,
                totalPages,
                pagesAfterDeadline,
                delayMinutes,
                remarks
        );
    }

    private LocalDateTime parseDeadline(String editionName){
        LocalDate currentDate=LocalDate.now();
        DayOfWeek dayOfWeek=currentDate.getDayOfWeek();
        String day=dayOfWeek.toString();
        LocalTime deadlineTime;
        LocalDate baseDate;
        if(day.equals("SUNDAY")){
            String timeStr=SATURDAY_PRODUCT_DEADLINES.get(editionName);
            deadlineTime=LocalTime.parse(timeStr);
            baseDate =timeStr.equals("00:00")
                    ? LocalDate.now()
                    : LocalDate.now().minusDays(1);
        }else{
            String timeStr=PRODUCT_DEADLINES.get(editionName);
            deadlineTime=LocalTime.parse(timeStr);
            baseDate =timeStr.equals("00:00")
                    ? LocalDate.now()
                    : LocalDate.now().minusDays(1);
        }
        return LocalDateTime.of(baseDate,deadlineTime);
    }

    private LocalDateTime parsePageTime(String timeStr){
        try{
            ZonedDateTime pageTime=ZonedDateTime.parse(timeStr,TIME_FORMATTER);
            LocalDateTime ldt = pageTime.toLocalDateTime();

            // 🔹 Round seconds to nearest minute
            int second = ldt.getSecond();
            if (second > 30) {
                ldt = ldt.plusMinutes(1).withSecond(0);
            } else {
                ldt = ldt.withSecond(0);
            }

            return ldt;
        } catch (Exception e) {
            throw new RuntimeException("Failed to parse time string: " + timeStr, e);
        }
    }

//    private ZonedDateTime roundSeconds(ZonedDateTime time){
//        return (time.getSecond()>30)
//                ? time.plusMinutes(1).withSecond(0)
//                :time.withSecond(0);
//    }

    private int extractPageNumber(String fileName){
        try {
            String[] parts=fileName.split("_");
            return Integer.parseInt(parts[3]);
        }catch (Exception ignored){

        }
        return -1;
    }

    private void createHeader(Sheet sheet){
        String[] headers={
                "Publications", "Schedule LPR", "Actual LPR", "Pgn",
                "Pgs After LPRS", "Delay", "Remarks"
        };

        Row headerRow=sheet.createRow(0);
        for (int i=0;i< headers.length;i++){
            headerRow.createCell(i).setCellValue(headers[i]);
        }
    }

    private void writeReportRow(Sheet sheet,int rowNum,EditionReport report){
        Row row=sheet.createRow(rowNum);
        row.createCell(0).setCellValue(report.publication);
        row.createCell(1).setCellValue(report.scheduleLpr);
        row.createCell(2).setCellValue(report.actualLpr);
        row.createCell(3).setCellValue(report.totalPages);
        row.createCell(4).setCellValue(report.pagesAfterDeadline);
        row.createCell(5).setCellValue(report.delayMinutes);
        row.createCell(6).setCellValue(report.remarks);
    }

    private void autosizeColumns(Sheet sheet){
        for (int i = 0; i < 7; i++) {
            sheet.autoSizeColumn(i);
        }
    }


    private static class EditionReport{
        String publication, scheduleLpr, actualLpr, remarks;
        int totalPages, pagesAfterDeadline;
        long delayMinutes;

        EditionReport(String publication,String scheduleLpr,String actualLpr,int totalPages,int pagesAfterDeadline,long delayMinutes,String remarks){
            this.publication=publication;
            this.scheduleLpr=scheduleLpr;
            this.actualLpr=actualLpr;
            this.totalPages=totalPages;
            this.pagesAfterDeadline=pagesAfterDeadline;
            this.delayMinutes=delayMinutes;
            this.remarks=remarks;
        }
    }
}




