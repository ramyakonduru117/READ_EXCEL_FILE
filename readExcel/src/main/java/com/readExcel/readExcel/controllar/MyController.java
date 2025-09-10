package com.readExcel.readExcel.controllar;

import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;

import org.apache.poi.sl.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.PictureData;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

import com.google.gson.JsonArray;
import com.google.gson.JsonObject;

@RestController
public class MyController {
	@Value("${scan.application.screen.path}")
	private String scanApplicationScreenPath;
	
	@PostMapping("/read")
	public JsonObject readExcelMethod(@RequestParam("file") MultipartFile file) throws IOException {
		InputStream inputStream = file.getInputStream();
		Workbook workbook = new XSSFWorkbook(inputStream);
		JsonObject jsonObject = new JsonObject();
		
		for(int i = 0;i<workbook.getNumberOfSheets();i++) {
			org.apache.poi.ss.usermodel.Sheet sheet = workbook.getSheetAt(i);
			JsonObject insideObject = new JsonObject();
			for(int j= 0;j<sheet.getRow(i).getPhysicalNumberOfCells();j++) {
				JsonArray jsonArray = new JsonArray();
				for(Row row : sheet) {
					if(row.getRowNum()!=0) {
		        	 for(Cell cell : row) {
		        		 if(cell.getColumnIndex()==j) {
		        			 if(cell.getCellType() == CellType.ERROR) {
		        				 String imagePath = "";
		        				 for(PictureData pic : workbook.getAllPictures()) {
		        					 String Extension = pic.suggestFileExtension();
		        					 byte[] picData = pic.getData();
		        					  imagePath = scanApplicationScreenPath + "//" + "ExcelImage." + Extension;
		        					 FileOutputStream fos = new FileOutputStream(imagePath);
		        					 fos.write(picData);
		        					// jsonArray.add(imagePath);
		        				 }
		        				 jsonArray.add(imagePath);
		        					 
		        			 }
		        			 else {
		        			 jsonArray.add(cell.toString());
		        			 }
		        
		        		 }
		        	
					}
		         }
	             insideObject.add(sheet.getRow(0).getCell(j).toString(),jsonArray );	
			}	
		jsonObject.add(sheet.getSheetName(),insideObject );
		}
		}
		workbook.close();
		inputStream.close();
		
		return jsonObject;
	}
}
