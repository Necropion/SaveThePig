package com.example.Auditor.Controller;

import java.time.format.DateTimeFormatter;
import java.util.ArrayList;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;
import com.example.Auditor.DTO.Transaction;


@RestController
@RequestMapping("/transaction")
public class TransactionController {
    
    public ArrayList<Transaction> readTransactions() {

        String transactionRecordsPath = "";

        try {

        Workbook wb = new XSSFWorkbook(transactionRecordsPath);
        Sheet sh = wb.getSheetAt(0);

        ArrayList<Transaction> transactionList = new ArrayList<>();

        for (var i = 0; i < sh.getLastRowNum()-1; i++) {

            Row r = sh.getRow(i+1);
            Transaction t = new Transaction();

            String dateString = r.getCell(0).toString();
            DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd MM yyyy");
            t.date = r.getCell(0).toString();

            transactionList.add(t);
        }

        return transactionList;

        } catch(Exception e) {
            System.out.println("There was a problem reading the Excel File");
            return null;
        }
    }
}
