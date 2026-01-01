package com.excel;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;

public class excel {
	public static void main(String[] args) throws IOException
	{
		System.setProperty("webdriver.chrome.driver","E:\\SeleniumTesting\\131\\chromedriver-win64\\chromedriver-win64\\chromedriver.exe");
		WebDriver driver=new ChromeDriver();
		
		driver.get("https://demo.guru99.com/test/newtours/index.php");
		
		//to read data from excel file
		FileInputStream fis=new FileInputStream("E:\\SeleniumTesting\\excelfile\\demo.xlsx");
		
		//create workbook
		XSSFWorkbook wd=new XSSFWorkbook(fis);
		
		//create sheet
		XSSFSheet sh=wd.getSheet("Sheet1");
		
		//Create row
		XSSFRow ro=sh.getRow(1);
		
		//create cell
		XSSFCell ce=ro.getCell(0);
		
		//get cell value
		String un=ce.getStringCellValue();
		
		//print cell value 1
		System.out.println(un);
		
		//2nd cell value get
		XSSFCell cel=ro.getCell(1);
		
		String un1=cel.getStringCellValue();
		
		//print cell value 2
		System.out.println(un1);
		
		//pass value to crhome driver file username login page
		//driver.findElement(By.name("userName")).sendKeys(un);
		
		//password login page
		//driver.findElement(By.name("password")).sendKeys(un1);
		
		//write data
		XSSFCell cc=sh.getRow(1).createCell(2);
		cc.setCellValue("status");
		
		//for write data in excel sheet
		FileOutputStream fos=new FileOutputStream("E:\\SeleniumTesting\\excelfile\\demo.xlsx");
		wd.write(fos);
	}
}
