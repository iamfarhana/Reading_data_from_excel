package Data_driven.framework;
import java.io.FileInputStream;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
public class Read_data_from_excel {
	public static void main(String[] args) {
String excelFilePath="C:\\Users\\user\\eclipse-workspace\\framework\\src\\main\\java\\Data_driven\\framework\\Snap_Store_TestCases.xlsx";
try {
	FileInputStream file= new 	FileInputStream(excelFilePath);
	Workbook wb = new XSSFWorkbook(file);
	  Sheet sheet = wb.getSheet("Sheet1");
	  int rows = sheet.getPhysicalNumberOfRows();
      int cols = sheet.getRow(0).getLastCellNum();
      
      for (int i=0;i<rows;i++) {
    	  Row row= sheet.getRow(i);
    	  if (row == null) 
				continue;
    	  for(int j=0;j<cols;j++) {
    		  Cell cell=row.getCell(j);
    		  if (cell == null) {
            //      System.out.print(" | ");
                  continue;
              }
    		  
    		   switch (cell.getCellType()) {
    		   case STRING:
                   System.out.print(cell.getStringCellValue());
                   break;

               case NUMERIC:
                   System.out.print(cell.getNumericCellValue());
                   break;

               case BOOLEAN:
                   System.out.print(cell.getBooleanCellValue());
                   break;

               case BLANK:
                   System.out.print("!");
                   break;
                   
               default:
                   System.out.print("Unknown");
                   break;
           }
    		    
    		   System.out.println();
          }
      }
    	  wb.close();
          file.close();
      
      } catch(Exception e) {
	System.out.println("Error" + e.getMessage());
}
	}
	
}

