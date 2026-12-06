# Data model mapping

The Excel connector validates workbook sheet names, Excel ListObject names and column order before it allows the application to operate. These are mapped from the supplied `IMS.xlsm` workbook and `ImsSchema.cs`.

| Logical table | Excel sheet | Excel table | Primary key |
|---|---|---|---|
| Users | Users | `tblUsers` | UserID |
| Products | Products | `tblProducts` | ProductID |
| Categories | Categories | `tblCategories` | CategoryID |
| Suppliers | Suppliers | `tblSuppliers` | SupplierID |
| Customers | Customers | `tblCustomers` | CustomerID |
| Sales | Sales | `tblSales` | SaleID |
| SaleDetails | SaleDetails | `tblSaleDetails` | SaleDetailID |
| Purchases | Purchases | `tblPurchases` | PurchaseID |
| PurchaseDetails | PurchaseDetails | `tblPurchaseDetails` | PurchaseDetailID |
| Inventory | Inventory | `tblStockMovements` | MovementID |
| Expenses | Expenses | `tblExpenses` | ExpenseID |
| Settings | Settings | `tblSettings` | SettingKey |
| AuditLog | AuditLog | `tblAuditLog` | Append-only row (SQLite adds an internal AuditId) |

## Important fields

- **Products:** `ProductID, Barcode, ProductName, Category, Brand, SupplierID, PurchasePrice, SellingPrice, Stock, MinStock, MaxStock, Unit, ExpiryDate, Description, Status, CreatedDate`.
- **Sales:** `SaleID, InvoiceNo, CustomerID, SaleDate, Subtotal, Discount, Tax, GrandTotal, UserID`.
- **SaleDetails:** `SaleDetailID, SaleID, ProductID, Quantity, Price, CostPrice, Discount, Total`.
- **Purchases:** `PurchaseID, SupplierID, PurchaseDate, TotalCost, UserID`.
- **PurchaseDetails:** `PurchaseDetailID, PurchaseID, ProductID, Quantity, PurchasePrice, Total`.
- **Inventory movements:** `MovementID, MovementDate, ProductID, MovementType, Quantity, StockAfter, ReferenceID, UserID`.
- **Users:** `UserID, Username, Password, FullName, Role, Status, CreatedDate`.

The supplied workbook's default category names are Grocery, Electronics, Clothing, Cosmetics, Household, Stationery and Beverages. A built-in Walk-in Customer (`CUS-00000`) is also seeded if missing.

The SQLite tables use the same business columns. SQLite `AuditLog` includes an additional internal `AuditId` because the Excel table is append-only and has no stable key column. The SQLite provider currently relies on application validations and transaction batches; the schema does not define a full set of database-level foreign-key constraints.

Changing sheet names, table names, column names or column order in your workbook may cause schema validation to fail safely. Do not rename these tables/columns unless you also update and retest `ImsSchema.cs` and the workbook provider.
