package com.demo;

import org.junit.jupiter.api.*;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import io.github.bonigarcia.wdm.WebDriverManager;
import org.apache.poi.ss.usermodel.DataFormatter; 
import java.io.*;
import java.time.Duration;

public class LoginExcelWriteResultTest {

    private WebDriver driver;
    private WebDriverWait wait; 
    private final int TIMEOUT_SECONDS = 2; // Thời gian chờ tối đa (2 giây)

    // URL trang đăng nhập
    private final String LOGIN_URL = "https://nxbxaydung.com.vn/customer/login";
    private final String SUCCESS_URL_PARTIAL = "https://nxbxaydung.com.vn/";

    // Locators
    private final By USERNAME_FIELD = By.name("Username"); 
    private final By PASSWORD_FIELD = By.name("Password"); 
    private final By LOGIN_BUTTON = By.cssSelector("button.login_email-btn");
    private final By ERROR_MESSAGE_LABEL = By.cssSelector("div.alert.alert-danger");

    private Workbook workbook;
    private Sheet sheet;
    private String excelPath = "C:/Users/admin/Desktop/dacn/test2.xlsx";

    @BeforeEach
    public void setUp() throws Exception {
        // Cấu hình WebDriver
        WebDriverManager.chromedriver().setup();
        driver = new ChromeDriver();
        driver.manage().window().maximize();
        
        // Khởi tạo WebDriverWait
        wait = new WebDriverWait(driver, Duration.ofSeconds(TIMEOUT_SECONDS));

        // Khởi tạo Workbook 
        FileInputStream fis = new FileInputStream(excelPath);
        workbook = new XSSFWorkbook(fis);
        sheet = workbook.getSheetAt(0);
        fis.close();
    }

    @AfterEach
    public void tearDown() throws Exception {
        if (driver != null) {
            driver.quit();
        }

        // Ghi kết quả vào Excel
        FileOutputStream fos = new FileOutputStream(excelPath);
        workbook.write(fos);
        fos.close();
        workbook.close();
    }

    // Hàm login
    private void performLogin(String username, String password) {
        driver.get(LOGIN_URL);
        driver.findElement(USERNAME_FIELD).clear();
        driver.findElement(USERNAME_FIELD).sendKeys(username);
        driver.findElement(PASSWORD_FIELD).clear();
        driver.findElement(PASSWORD_FIELD).sendKeys(password);
        driver.findElement(LOGIN_BUTTON).click();
    }

    private String getCellString(Cell cell) {
        if (cell == null) return "";

        DataFormatter formatter = new DataFormatter();
        return formatter.formatCellValue(cell).trim();
    }

    @Test
    public void testLoginAndWriteResult() throws Exception {
        // Bắt đầu từ hàng 1 (bỏ qua tiêu đề)
        for (int i = 1; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;

            // Đọc username/password
            String username = getCellString(row.getCell(0));
            String password = getCellString(row.getCell(1));

            System.out.println("    LOGIN : " + username + " / " + password);

            performLogin(username, password);
            
            String resultMessage;

            // Trường hợp 1: Tên đăng nhập hoặc mật khẩu bị bỏ trống
            if (username.isEmpty() || password.isEmpty()) {
                try {
                    // thông báo lỗi xuất hiện (nếu nhập trống)
                    wait.until(ExpectedConditions.visibilityOfElementLocated(ERROR_MESSAGE_LABEL));
                    WebElement errorMessageElement = driver.findElement(ERROR_MESSAGE_LABEL);
                    resultMessage = "LỖI NHẬP DỮ LIỆU: " + errorMessageElement.getText();
                } catch (TimeoutException e) {
                    resultMessage = "LỖI HỆ THỐNG ";
                }
            } else {
                // Trường hợp 2: (Kiểm thử đăng nhập hợp lệ/không hợp lệ)
                try {
                    // chờ khi URL Thành công 
                    // hoặc thông báo lỗi xuất hiện (Thất bại)
                    wait.until(ExpectedConditions.or(
                        ExpectedConditions.urlContains(SUCCESS_URL_PARTIAL),
                        ExpectedConditions.visibilityOfElementLocated(ERROR_MESSAGE_LABEL)
                    ));

                    String currentUrl = driver.getCurrentUrl();

                    if (currentUrl.contains(SUCCESS_URL_PARTIAL) && !currentUrl.contains(LOGIN_URL)) {
                        // Đăng nhập thành công và chuyển hướng
                        resultMessage = "THÀNH CÔNG";
                    } else {
                        // Đăng nhập thất bại (và thông báo lỗi đã xuất hiện)
                        WebElement errorMessageElement = driver.findElement(ERROR_MESSAGE_LABEL);
                        resultMessage = "THẤT BẠI: " + errorMessageElement.getText();
                    }
                } catch (TimeoutException e) {
                    resultMessage = "Thất bại: Sai thông tin đăng nhập";
                } catch (NoSuchElementException e) {
                    resultMessage = "LỖI THÔNG TIN";
                }
            }

            // Ghi kết quả vào cột thứ 3
            Cell cell = row.getCell(2);
            if (cell == null) cell = row.createCell(2);
            cell.setCellValue(resultMessage);

            // Tải lại trang chuẩn bị cho lần kiểm thử tiếp theo
            driver.navigate().refresh();
        }
    }
}