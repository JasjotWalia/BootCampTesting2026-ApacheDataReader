package ApacheDataReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataReaderSingle {

	public static void main(String[] args) throws Exception {
		// TODO Auto-generated method stub
		File src=new File("./ApacheDataReader/Apache.xlsx");
		FileInputStream fis=new FileInputStream(src);
		XSSFWorkbook wb= new XSSFWorkbook(fis);
		XSSFSheet sheet=wb.getSheetAt(0);
		
		String data=sheet.getRow(0).getCell(0).getStringCellValue();
		System.out.print(data);
		wb.close();
		
	}

}