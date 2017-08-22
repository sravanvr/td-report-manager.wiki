Welcome to the td-report-manager wiki!
Test Data Manager allows you access test data from Excel files with extensions XLS, XLSX and CSV.

 ![](https://github.com/sravanvr/images/blob/master/tdmanager.png)
 
You need to pass row number and column number to Test Data Manager in order to retrieve test data or write test data back to the test data sheet.
 
In the above sample sheet, observe the line numbers from 1 to 6 given by Excel for each row. You use this number to specify the row number that you want Test Data Manger get data from. You can specify columns either by providing column names (For example in the above sheet, ID, Name, Field and Country are column names) or by column numbers. You need to identify each column number sequentially beginning with index number 1. For example the column number of “ID” is 1, “Name” is 2, “Field” is 3 and “Country” is 4.
 
Note that this indexing is for public usage (for end users) to avoid confusion in identifying row numbers and column numbers. But behind the screens, Test Data Manager Component follows zero based indexing as required by the open source API it uses.
Refer the design documentation for more details.
 
Usage:
 
1. Instantiate this library as shown below.
 
            TestData td = new TestData ("MyData.xlsx");
            Or
            TestData td = new TestData ("MyExcel.xls");
            Or
            TestData td = new TestData ("MyExcel.csv");
           
2. Begin accessing your test data. 
          Like this….
               System.out.print ( td.get (2,"NAME") );
               by specifying row number and column name that you want to retrieve data from.
 
          Or like this…
     System.out.print ( td.get (2,2) );
                 by specifying row number and column number that you want to retrieve data from.
 
3. Write data back to the currently active test data sheet whenever required.
 
          Like this…
     td.set (6,"Country", "USA");
                 by specifying row number, column name, and value to be inserted.
 
          Or like this…
     td.set (6, 1, "John Von Neumann");
                 by specifying row number, column number, and value to be inserted.
 
4. Freely shift between tabs in your excel and access data as required.
 
          Suppose user was originally doing this…
 
        TestData td = new TestData ("MyExcel.xls", "Sheet2");
                         for (int i = 1; i <= td.getRowCount(); i++ ){
                                                for (int j = 1; j <= td.getColCount(); j++){
                                                            System.out.print ( td.get (i, j)+ "  " );
                                                }
                        System.out.println();
            }
 
          Change the active worksheet and begin accessing data from a different sheet.
 
td.setActiveSheet("Sheet1");
 
for (int i = 1; i <= td.getRowCount(); i++){
                                                for (int j = 1; j <= td.getColCount(); j++){
                                                            System.out.print(td.get(i,j)+ "  " );
                                                }
                                                System.out.println();
}
 
5. Use explicit ID to provide a user defined key to each row in the test data sheet
    * Always first column is considered as explicit key.
    * Explicit ID could be numeric or string; whatever may it be, it must be unique; if a duplicate value is present then Test Data Manager will indicate about it.
 
          Access the test data by using explicit ID as shown below. First parameter in following method calls is the explicit ID and the second                  parameter is column name.
 
     TestData td = new TestData("MyExcel.xlsx", "Sheet2");
 
System.out.print(td.getByID("5","Name")+ "  " );
           System.out.print(td.getByID("4","Field")+ "  " );
           System.out.print(td.getByID("1","Country")+ "  " );
 
If the ID supplied is not available in the sheet then an error message will be thrown.
 
6. Explicit IDs can be used to update/insert data back into the test data sheet as well. The first parameter is the explicit ID to be inserted and the second and third parameters are column number and the value to be set.
 
TestData td = new TestData("MyExcel.xlsx", "Sheet2");
 
            td.setByID("10", 1,  "Abraham");
            td.setByID("10", 2,  "Lincoln");
            td.setByID("10", 3,  "President");
 
If the supplied ID does not exist in the sheet then a new row will be added at the end of the sheet and the data will be inserted in that row.
 
Note:
If user deletes some rows manually from the test data sheet, Excel still keeps some invisible blank rows. In the event of occurrence of this scenario, when “set” method is called, the Test Data Manager will insert a new row at the end of the sheet if the corresponding “explicit id” does not already exist in the test data sheet. When user views the Test Data sheet the new row may sometimes present after few blank rows because of the blank rows kept by the Excel it self. This is unavoidable at this time because of the need to write more code.
 
7. Finally DO NOT FORGET to call Close() method as this is where all closing activities of your Test Data will be performed.
td2.close();
 
 
Internal Design:
 
1. Internally both Row and Column indexing starts with zero.
2. td.getRowCount() function gives the zero based index of the last row in the current excel sheet. I.e. if there are 5 physical rows present in the test data sheet, this function returns 4.
3. However for end users this indexing has been abstracted by the framework for simplicity and to avoid confusion in determining row numbers and column numbers. For end users it’s always one based indexing for both rows and columns.
4. ExcelData and CSVData components implement a common interface called TestData. This is to enforce these two components have common methods and properties so that the user will be able to access test data from a CSV or Excel file via a simple common interface.
5. However the following two methods specified in the interface definition are not applicable to CSVData component. So these two methods are defined as dummy methods in CSVData just comply with the interface.
    * public void setActiveSheet(int activeSheet)
    * public void setActiveSheet(String activeSheet)
6.  
 
End Users Perspective:
 
1. If you have table header in the 0th row then it’s likely you may have your data residing from row number 1 onwards.
2. In this scenario, when you loop through the data using “for” loop remember to use “<=” in the looping condition.
 
Ex: Notice highlighted ‘for loop’ condition below.
 
                         TestData td = new TestData("MyExcel2.xls", "Sheet2", false);
                         for (int i = 1; i <= td.getRowCount(); i++){
                                                for (int j = 1; j <= td2.getColCount(); j++){
                                                            System.out.print(td.get(i,j)+ "  " );
                                                }
                                                System.out.println();
            }
1. <next point here>
 
 
Report Manager:
 
Report Manager allows you generate Excel based (both XLS and XLSX) reports by means of a simple interface. 
 
Usage:
 
1. Instantiate this library as shown below.
 
            ReportManager reporter = new ReportManager("MyReport.xls");
            Or
            ReportManager reporter = new ReportManager("Report1.xlsx");
           
2. Begin creating your report….
 
    * By first defining a header for your report.
 
                    String []header = {"Step Name", "Expected Value", "Actual Value", "Notes", "Test Status"};
 
    * Then create a sheet .
          reporter.createSheet("First", Arrays.asList( header));
 
               You can in fact create as many sheets as you like…
          reporter.createSheet("Second", Arrays.asList( header));
          reporter.createSheet("Third", Arrays.asList( header)); 
          And… so on…
 
    * Begin generating your report.
                       reporter.report(Arrays.asList(new String[]{"Step1", "Expected Val1", "Actual Val1", "Notes1", "PASS"}));           
                       reporter.report(Arrays.asList(new String[]{"Step2", "Expected Val2", "Actual Val2", "Notes2", "FAIL"}));
 
     continue as long as you like….
 
3. Finally DO NOT forget to close the Report Manager
 
reporter.close();
 
4. Report Manager has a public method called createSummary(). This method accepts an object of type ISummary as an argument. End user is expected to implement this interface to create his/her own Summary. When createSummary methid is called by the user, Report Manager gives a call back to user implemented Summary sheet to generate the Summary and attach it to the current workbook at index 0 (i.e. as the first sheet in the workbook).
          Note that, this Framework comes by default with a Summary sheet implementation. User may simply choose to use this Summary sheet      instead of implementing his/her own Summary.
 
