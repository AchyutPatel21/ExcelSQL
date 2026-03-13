# ExcelSQL

**ExcelSQL** is a C# utility designed to bridge the gap between Excel spreadsheets and SQL databases. It specifically focuses on identifying user-highlighted rows in an Excel file and generating the corresponding data structure for SQL updates.

## Key Features
- **Highlight Detection**: Automatically identifies rows with background colors in Excel.
- **Dynamic Mapping**: Maps Excel columns to SQL identifiers and update fields.
- **JSON Export**: Provides highlighted data in a clean JSON format for easy integration with backend APIs or database scripts.

## How it Works
1.  **Excel Preparation**: Highlight the cells/rows in your Excel sheet that need to be updated in the database.
2.  **Configuration**: Define which columns serve as your "WHERE" identifiers (e.g., `EmployeeID`).
3.  **Processing**: The utility reads the `.xlsx` file, skips the identifiers, and collects all highlighted cell values into a structured object.
4.  **Output**: Generates a list of updates that can be directly used to build SQL `UPDATE` statements.

## Tech Stack
-   **.NET Framework / Core**
-   **ClosedXML**: For high-performance Excel parsing.
-   **Newtonsoft.Json**: For structured data output.

## Getting Started
1.  Clone the repository.
2.  Restore NuGet packages: `dotnet restore` or via Visual Studio.
3.  Reference `ExcelHighlight` in your project or use the provided helper classes.

```csharp
var updates = ExcelHelper.GetHighlightedRows("path_to_excel.xlsx", "ID_Column_Name");
```
