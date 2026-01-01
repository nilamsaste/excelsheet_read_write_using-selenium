package com.excel;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.Select;

public class registerexcel {
	public static void main(String[] args) throws IOException
	{
		System.setProperty("webdriver.chrome.driver","E:\\SeleniumTesting\\131\\chromedriver-win64\\chromedriver-win64\\chromedriver.exe");
		WebDriver driver=new ChromeDriver();
		
		driver.get("https://demo.guru99.com/test/newtours/register.php");
		
		//to read data from excel file
		FileInputStream fis=new FileInputStream("E:\\SeleniumTesting\\excelfile\\register.xlsx");
		
		//create workbook
		XSSFWorkbook wd=new XSSFWorkbook(fis);
		
		//create sheet
		XSSFSheet sh=wd.getSheet("Sheet1");
		
		//Create row
		XSSFRow ro=sh.getRow(1);
		
		//create cell
		XSSFCell fn=ro.getCell(0);
		
		//get cell value
		String fname=fn.getStringCellValue();
		
		//print cell value 1
		System.out.println(fname);
		driver.findElement(By.name("firstName")).sendKeys(fname);
		
		//2nd cell value get
		XSSFCell ln=ro.getCell(1);
		
		String lname=ln.getStringCellValue();
		
		//print cell value 2
		System.out.println(lname);
		driver.findElement(By.name("lastName")).sendKeys(lname);
		
//	XSSFCell ph=ro.getCell(2);
//	String phone=(String)ph.getStringCellValue();
//	
//	System.out.println(phone);

		XSSFCell em=ro.getCell(3);
		String email=em.getStringCellValue();
		
		System.out.println(email);
		driver.findElement(By.name("userName")).sendKeys(email);
		
		XSSFCell ad=ro.getCell(4);
		String address=ad.getStringCellValue();
		
		System.out.println(address);
		driver.findElement(By.name("address1")).sendKeys(address);
		
		XSSFCell ct=ro.getCell(5);
		String city=ct.getStringCellValue();
		
		System.out.println(city);
		driver.findElement(By.name("city")).sendKeys(city);
		
		XSSFCell st=ro.getCell(6);
		String state=st.getStringCellValue();
		
		System.out.println(state);
		driver.findElement(By.name("state")).sendKeys(state);
		
		//XSSFCell pc=ro.getCell(7);
		//String postalco=pc.getStringCellValue();
		
		//System.out.println(postalco);
		
		XSSFCell cc=ro.getCell(8);
		String country=cc.getStringCellValue();
		
		System.out.println(country);
		WebElement w=driver.findElement(By.xpath("//select[@name='country']"));
		Select s=new Select(w);
		s.selectByVisibleText(country);
		
		
		XSSFCell un=ro.getCell(9);
		String uname=un.getStringCellValue();
		
		System.out.println(uname);
		driver.findElement(By.name("email")).sendKeys(uname);
		
		
		XSSFCell pwd=ro.getCell(10);
		String password=pwd.getStringCellValue();
		
		System.out.println(password);
		driver.findElement(By.name("password")).sendKeys(password);
		
		
		XSSFCell cpwd=ro.getCell(11);
		String cpassword=cpwd.getStringCellValue();
		
		System.out.println(cpassword);
		driver.findElement(By.name("confirmPassword")).sendKeys(cpassword);
		
	}
}
