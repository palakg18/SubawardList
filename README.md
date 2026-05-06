# SubawardList

SubawardList is a .NET 10 console application that reads Excel budget spreadsheets from a folder and extracts subrecipient information listed under **G. Other Direct Costs**.

The application prints:

1. Each Excel file name
2. The subrecipient names found in that file
3. A final distinct list of all subrecipients with their total subaward amount across all files

## Projects

This solution contains two projects:

- `SubawardList` - Console application
- `Unittest` - xUnit test project

## How to Run the Console App

Open the solution in Visual Studio.

Make sure `SubawardList` is set as the startup project.

Run the application using the green Start button.

The app reads Excel files from the `Files` folder.

## How to Run Tests

Open **Test Explorer** in Visual Studio:

Test → Test Explorer

Then click **Run All Tests**.

The test confirms that `SubawardBudgetExample1.xlsx` contains these 4 subrecipients:

- Indiana
- Mayo
- Purdue
- Florida

## NuGet Packages Used

- ClosedXML



## Assumptions

- The Excel files follow the same general format as the sample files.
- Subrecipient rows are located under the section named `G. Other Direct Costs`.
- Subrecipient names appear in the format `Subaward: {SubRecipientName}`.
- The application should support any number of subaward rows, including zero rows.
- The final total should group subrecipients by name and sum their amounts across all files.
- The output should be readable for non-technical staff.

## Questions I Would Ask If This Were Real Work

- Should rows with missing subrecipient names be skipped or reported?
- Should totals include only direct subaward rows, or also related exempt subaward cost rows?
- Can a workbook contain more than one worksheet with subaward information?
- Should the app support older `.xls` files or only `.xlsx` files?
- Should the final output be exported to a file such as CSV or Excel in addition to console output?

## Testing

One unit test is included to verify that `SubawardBudgetExample1.xlsx` returns exactly 4 expected subrecipients:

- Indiana
- Mayo
- Purdue
- Florida

## Author

Palak Gupta