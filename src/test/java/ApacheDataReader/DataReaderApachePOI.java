/*Read data from excel sheet using apache poi print multiple set of data*/


package ApacheDataReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataReaderApachePOI {

    public static void main(String[] args) throws Exception {

        File src = new File("./ApacheDataReader/Apache.xlsx");
        FileInputStream fis = new FileInputStream(src);
        XSSFWorkbook wb = new XSSFWorkbook(fis);
        XSSFSheet sheet = wb.getSheetAt(0);

        int rows = sheet.getLastRowNum();
        System.out.println("Total Rows: "+rows);
        int cols = sheet.getRow(0).getLastCellNum();
        for (int i = 0; i <= rows; i++) {

            Row row = sheet.getRow(i);

            for (int j = 0; j < cols; j++) {

                Cell cell = row.getCell(j);
                System.out.print(cell + "\t");
            }
            System.out.println();
        }

        wb.close();
        fis.close();
    }
}