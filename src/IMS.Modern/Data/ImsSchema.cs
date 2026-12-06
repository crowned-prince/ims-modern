namespace IMS.Modern.Data;

public sealed record TableDefinition(
    string Name,
    string SheetName,
    string ExcelTableName,
    string KeyColumn,
    string[] Columns,
    HashSet<string> NumericColumns,
    HashSet<string> DateColumns);

public static class ImsSchema
{
    private static TableDefinition Def(string name, string sheet, string excelName, string key,
        string columns, string numeric = "", string dates = "") =>
        new(name, sheet, excelName, key, columns.Split(','),
            new HashSet<string>(numeric.Split(',', StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase),
            new HashSet<string>(dates.Split(',', StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase));

    public static readonly IReadOnlyDictionary<string, TableDefinition> Tables =
        new Dictionary<string, TableDefinition>(StringComparer.OrdinalIgnoreCase)
        {
            ["Users"] = Def("Users", "Users", "tblUsers", "UserID",
                "UserID,Username,Password,FullName,Role,Status,CreatedDate", "", "CreatedDate"),
            ["Products"] = Def("Products", "Products", "tblProducts", "ProductID",
                "ProductID,Barcode,ProductName,Category,Brand,SupplierID,PurchasePrice,SellingPrice,Stock,MinStock,MaxStock,Unit,ExpiryDate,Description,Status,CreatedDate",
                "PurchasePrice,SellingPrice,Stock,MinStock,MaxStock", "ExpiryDate,CreatedDate"),
            ["Categories"] = Def("Categories", "Categories", "tblCategories", "CategoryID",
                "CategoryID,CategoryName,Description"),
            ["Suppliers"] = Def("Suppliers", "Suppliers", "tblSuppliers", "SupplierID",
                "SupplierID,SupplierName,ContactPerson,Phone,Email,Address,TotalPurchases,CreatedDate",
                "TotalPurchases", "CreatedDate"),
            ["Customers"] = Def("Customers", "Customers", "tblCustomers", "CustomerID",
                "CustomerID,CustomerName,Phone,Email,Address,TotalSpent,RegistrationDate",
                "TotalSpent", "RegistrationDate"),
            ["Sales"] = Def("Sales", "Sales", "tblSales", "SaleID",
                "SaleID,InvoiceNo,CustomerID,SaleDate,Subtotal,Discount,Tax,GrandTotal,UserID",
                "Subtotal,Discount,Tax,GrandTotal", "SaleDate"),
            ["SaleDetails"] = Def("SaleDetails", "SaleDetails", "tblSaleDetails", "SaleDetailID",
                "SaleDetailID,SaleID,ProductID,Quantity,Price,CostPrice,Discount,Total",
                "Quantity,Price,CostPrice,Discount,Total"),
            ["Purchases"] = Def("Purchases", "Purchases", "tblPurchases", "PurchaseID",
                "PurchaseID,SupplierID,PurchaseDate,TotalCost,UserID", "TotalCost", "PurchaseDate"),
            ["PurchaseDetails"] = Def("PurchaseDetails", "PurchaseDetails", "tblPurchaseDetails", "PurchaseDetailID",
                "PurchaseDetailID,PurchaseID,ProductID,Quantity,PurchasePrice,Total", "Quantity,PurchasePrice,Total"),
            ["Inventory"] = Def("Inventory", "Inventory", "tblStockMovements", "MovementID",
                "MovementID,MovementDate,ProductID,MovementType,Quantity,StockAfter,ReferenceID,UserID",
                "Quantity,StockAfter", "MovementDate"),
            ["Expenses"] = Def("Expenses", "Expenses", "tblExpenses", "ExpenseID",
                "ExpenseID,ExpenseDate,Category,Description,Amount,UserID", "Amount", "ExpenseDate"),
            ["Settings"] = Def("Settings", "Settings", "tblSettings", "SettingKey",
                "SettingKey,SettingValue"),
            ["AuditLog"] = Def("AuditLog", "AuditLog", "tblAuditLog", "",
                "LogDate,LogTime,Username,Action,RecordID,Description", "", "LogDate")
        };

    public static TableDefinition Get(string name) => Tables.TryGetValue(name, out var def)
        ? def : throw new InvalidOperationException($"Unknown data table: {name}");

    public static readonly string[] SeedCategories =
    [
        "CAT-00001|Grocery|Food and daily-use items",
        "CAT-00002|Electronics|Devices and accessories",
        "CAT-00003|Clothing|Garments and footwear",
        "CAT-00004|Cosmetics|Beauty and personal care",
        "CAT-00005|Household|Home and cleaning items",
        "CAT-00006|Stationery|Office and school supplies",
        "CAT-00007|Beverages|Drinks and juices"
    ];
}

public enum MutationKind { Insert, Update, Delete }
public sealed record StoreMutation(MutationKind Kind, string Table, string Key, Dictionary<string, object?> Values);
