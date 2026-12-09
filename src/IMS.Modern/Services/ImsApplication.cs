using IMS.Modern.Data;
using IMS.Modern.Security;
using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace IMS.Modern.Services;

public sealed class ImsApplication : IDisposable
{
    private IImsStore? _store;
    private SessionUser? _session;
    private DateTime _lastActivity;
    private readonly object _gate = new();
    private readonly AdminIdentityStore _adminIdentity = new();
    private readonly Dictionary<string, (int Failures, DateTime LockedUntil)> _loginAttempts = new(StringComparer.OrdinalIgnoreCase);
    private static readonly TimeSpan SessionLifetime = TimeSpan.FromMinutes(25);
    private const int MaxFailedLogins = 5;
    private static readonly TimeSpan LoginLockout = TimeSpan.FromMinutes(5);

    private sealed record SessionUser(string UserID, string Username, string FullName, string Role);

    public ImsApplication() => _adminIdentity.Initialize();

    public bool IsConnected => _store is not null;

    public void Connect(IImsStore store)
    {
        lock (_gate)
        {
            _session = null;
            var previous = _store;
            _store = null;
            previous?.Dispose();
            try
            {
                store.Initialize();
                _store = store;
                EnsureSeedData();
                SyncPrimaryAdminToConnectedStore();
            }
            catch
            {
                _store = null;
                store.Dispose();
                throw;
            }
        }
    }

    public object Status()
    {
        lock (_gate)
        {
            if (_store is null) return new { connected = false, setupRequired = false };
            var users = Read("Users");
            bool setupCompleted = Setting("SetupCompleted", "No").Equals("Yes", StringComparison.OrdinalIgnoreCase);
            AdminIdentity? sharedAdmin = _adminIdentity.Get();
            bool usableAdmin = users.Any(u => S(u, "Role") == "ADMIN" && S(u, "Status") == "Active") &&
                               (sharedAdmin is null || users.Any(u => S(u, "Username").Equals(sharedAdmin.Username, StringComparison.OrdinalIgnoreCase) && S(u, "Status") == "Active"));
            bool setupRequired = sharedAdmin is null && users.Count == 0 && !setupCompleted;
            bool inconsistent = sharedAdmin is null && ((users.Count > 0 && !usableAdmin) || (users.Count == 0 && setupCompleted));
            return new
            {
                connected = true,
                backend = _store.BackendName,
                location = _store.Location,
                setupRequired,
                inconsistent,
                loggedIn = IsSessionValid(),
                user = _session is null ? null : new { _session.Username, _session.FullName, _session.Role }
            };
        }
    }

    public object Handle(string action, JsonElement payload)
    {
        lock (_gate)
        {
            if (action == "app.status") return Status();
            if (action == "auth.login") return Login(Payload(payload));
            if (action == "auth.setup") return Setup(Payload(payload));
            if (action == "auth.logout") { _session = null; return new { signedOut = true }; }
            if (_store is null) throw new InvalidOperationException("Choose a data source first.");
            if (action == "auth.status") return Status();

            RequireSession();
            _lastActivity = DateTime.Now;

            return action switch
            {
                "dashboard.get" => Dashboard(Payload(payload)),
                "sales.invoice.get" => InvoiceDetails(Payload(payload)),
                "table.list" => TableList(Payload(payload)),
                "record.save" => SaveRecord(Payload(payload)),
                "record.delete" => DeleteRecord(Payload(payload)),
                "users.save" => SaveUser(Payload(payload)),
                "sales.complete" => CompleteSale(Payload(payload)),
                "purchases.complete" => CompletePurchase(Payload(payload)),
                "stock.adjust" => AdjustStock(Payload(payload)),
                "report.run" => RunReport(Payload(payload)),
                "settings.save" => SaveSettings(Payload(payload)),
                "password.change" => ChangePassword(Payload(payload)),
                "backup.create" => CreateBackup(),
                "backup.list" => ListBackups(),
                "backup.delete" => DeleteBackup(Payload(payload)),
                "health.run" => HealthCheck(),
                "audit.list" => TableList(new Dictionary<string, object?> { ["table"] = "AuditLog" }),
                "export.csv" => ExportCsv(Payload(payload)),
                _ => throw new InvalidOperationException("That action is not available.")
            };
        }
    }

    private void EnsureSeedData()
    {
        if (_store is null) return;
        var changes = new List<StoreMutation>();
        if (Read("Categories").Count == 0)
        {
            foreach (var item in ImsSchema.SeedCategories)
            {
                var p = item.Split('|');
                changes.Add(Insert("Categories", D("CategoryID", p[0], "CategoryName", p[1], "Description", p[2])));
            }
        }
        if (Find("Customers", "CUS-00000") is null)
            changes.Add(Insert("Customers", D("CustomerID", "CUS-00000", "CustomerName", "Walk-in Customer", "Phone", "", "Email", "", "Address", "", "TotalSpent", 0d, "RegistrationDate", DateTime.Today)));
        if (Read("Settings").Count == 0)
        {
            var defaults = new Dictionary<string, string>
            {
                ["ShopName"] = "My Retail Shop", ["ShopAddress"] = "Main Street, Your City", ["ShopPhone"] = "0300-0000000",
                ["CurrencySymbol"] = "Rs.", ["TaxEnabled"] = "No", ["TaxRate"] = "0",
                ["SystemVersion"] = "1.1.0", ["LastProductNo"] = "0", ["LastCategoryNo"] = "7",
                ["LastSupplierNo"] = "0", ["LastCustomerNo"] = "0", ["LastSaleNo"] = "0", ["LastInvoiceNo"] = "0",
                ["LastSaleDetailNo"] = "0", ["LastPurchaseNo"] = "0", ["LastPurchaseDetailNo"] = "0",
                ["LastMovementNo"] = "0", ["LastExpenseNo"] = "0", ["LastUserNo"] = "0",
                ["RememberedUser"] = "", ["LastBackupDate"] = "", ["HideSheets"] = "Yes",
                ["AutoSave"] = "Yes", ["AutoBackup"] = "Yes", ["InvoiceFooter"] = "Thank you for shopping with us!",
                ["BackupFolder"] = "", ["AppMode"] = "No"
            };
            foreach (var item in defaults) changes.Add(Insert("Settings", D("SettingKey", item.Key, "SettingValue", item.Value)));
        }
        if (changes.Count > 0) _store.Apply(changes);
    }

    private void SyncPrimaryAdminToConnectedStore()
    {
        if (_store is null) return;

        var users = Read("Users");
        AdminIdentity? shared = _adminIdentity.Get();

        // On the first modern-app connection, adopt the active administrator
        // from an existing IMS workbook/database. Never invent a default password.
        if (shared is null)
        {
            var legacyAdmin = users.FirstOrDefault(x =>
                S(x, "Role").Equals("ADMIN", StringComparison.OrdinalIgnoreCase) &&
                S(x, "Status").Equals("Active", StringComparison.OrdinalIgnoreCase) &&
                !string.IsNullOrWhiteSpace(S(x, "Password")));
            if (legacyAdmin is not null)
            {
                _adminIdentity.TryCreate(new AdminIdentity(
                    S(legacyAdmin, "Username"), S(legacyAdmin, "Password"),
                    S(legacyAdmin, "FullName"), "Active"));
                shared = _adminIdentity.Get();
            }
        }

        if (shared is null) return;
        if (!shared.Status.Equals("Active", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The shared primary administrator is disabled. Restore an active administrator before connecting another data source.");

        var local = users.FirstOrDefault(x => S(x, "Username").Equals(shared.Username, StringComparison.OrdinalIgnoreCase));
        var changes = new List<StoreMutation>();
        if (local is null)
        {
            string localUserId = NextId("USR", "LastUserNo", changes);
            changes.Add(Insert("Users", D("UserID", localUserId, "Username", shared.Username,
                "Password", shared.PasswordHash, "FullName", shared.FullName, "Role", "ADMIN",
                "Status", "Active", "CreatedDate", DateTime.Today)));
            changes.Add(Audit("SHARED_ADMIN_SYNCED", localUserId,
                "Shared primary administrator provisioned in this data source", shared.Username));
        }
        else
        {
            if (!S(local, "Role").Equals("ADMIN", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("The shared administrator username is already used by a non-administrator account in this data source. Resolve the duplicate username before connecting.");

            string id = S(local, "UserID");
            bool needsUpdate = !S(local, "Password").Equals(shared.PasswordHash, StringComparison.Ordinal) ||
                               !S(local, "FullName").Equals(shared.FullName, StringComparison.Ordinal) ||
                               !S(local, "Status").Equals("Active", StringComparison.OrdinalIgnoreCase);
            if (needsUpdate)
            {
                changes.Add(Update("Users", id, D("Password", shared.PasswordHash,
                    "FullName", shared.FullName, "Role", "ADMIN", "Status", "Active")));
                changes.Add(Audit("SHARED_ADMIN_SYNCED", id,
                    "Shared primary administrator credential/profile synchronized", shared.Username));
            }
        }

        if (!Setting("SetupCompleted", "No").Equals("Yes", StringComparison.OrdinalIgnoreCase))
        {
            UpsertSetting(changes, "SetupCompleted", "Yes");
            UpsertSetting(changes, "SetupCompletedOn", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
        }

        if (changes.Count > 0) _store.Apply(changes);
    }

    private object Setup(Dictionary<string, object?> p)
    {
        if (_store is null) throw new InvalidOperationException("Choose a data source first.");
        var users = Read("Users");
        bool marker = Setting("SetupCompleted", "No").Equals("Yes", StringComparison.OrdinalIgnoreCase);
        if (_adminIdentity.Get() is not null || users.Count > 0 || marker)
            throw new InvalidOperationException("Administrator setup is already completed or this data source is inconsistent. Sign in or restore a trusted backup; do not create a second first-run administrator.");

        string username = V(p, "username").Trim();
        string fullName = V(p, "fullName").Trim();
        string password = V(p, "password");
        ValidateUsername(username);
        if (fullName.Length < 2) throw new InvalidOperationException("Enter the administrator's full name.");
        string? problem = PasswordHasher.PasswordPolicyError(password, username);
        if (problem is not null) throw new InvalidOperationException(problem);

        var mutations = new List<StoreMutation>();
        string userId = NextId("USR", "LastUserNo", mutations);
        string passwordHash = PasswordHasher.Hash(password);
        mutations.Add(Insert("Users", D("UserID", userId, "Username", username, "Password", passwordHash,
            "FullName", fullName, "Role", "ADMIN", "Status", "Active", "CreatedDate", DateTime.Today)));
        mutations.Add(Insert("Settings", D("SettingKey", "SetupCompleted", "SettingValue", "Yes")));
        mutations.Add(Insert("Settings", D("SettingKey", "SetupCompletedOn", "SettingValue", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture))));
        mutations.Add(Audit("SETUP", userId, "Initial shared administrator account created", username));
        var identity = new AdminIdentity(username, passwordHash, fullName, "Active");
        if (!_adminIdentity.TryCreate(identity))
            throw new InvalidOperationException("A shared administrator already exists for this Windows profile. Sign in with that account instead.");
        try
        {
            _store.Apply(mutations);
        }
        catch
        {
            _adminIdentity.DeleteIfUsernameMatches(username);
            throw;
        }
        _session = new SessionUser(userId, username, fullName, "ADMIN");
        _lastActivity = DateTime.Now;
        return new { created = true, user = new { username, fullName, role = "ADMIN" } };
    }

    private object Login(Dictionary<string, object?> p)
    {
        if (_store is null) throw new InvalidOperationException("Choose a data source first.");
        string username = V(p, "username").Trim();
        string password = V(p, "password");
        if (username.Length == 0 || password.Length == 0 || username.Length > 30)
            throw new UnauthorizedAccessException("The username or password is incorrect, or the account is disabled.");

        string throttleKey = username.ToUpperInvariant();
        if (_loginAttempts.TryGetValue(throttleKey, out var attempt) && attempt.LockedUntil > DateTime.UtcNow)
            throw new UnauthorizedAccessException("Too many failed sign-in attempts. Try again in five minutes.");

        var shared = _adminIdentity.Get();
        Dictionary<string, object?>? user = null;
        bool authenticated = false;
        bool isSharedAdmin = shared is not null && shared.Username.Equals(username, StringComparison.OrdinalIgnoreCase);

        if (isSharedAdmin)
        {
            authenticated = shared!.Status.Equals("Active", StringComparison.OrdinalIgnoreCase) &&
                           PasswordHasher.Verify(password, shared.PasswordHash);
            if (authenticated)
            {
                user = Read("Users").FirstOrDefault(x => S(x, "Username").Equals(shared.Username, StringComparison.OrdinalIgnoreCase));
                if (user is null || !S(user, "Role").Equals("ADMIN", StringComparison.OrdinalIgnoreCase) ||
                    !S(user, "Status").Equals("Active", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The shared administrator has not been synchronized into this data source. Disconnect and reconnect, then try again.");
                if (PasswordHasher.NeedsUpgrade(shared.PasswordHash))
                {
                    string upgradedHash = PasswordHasher.Hash(password);
                    _adminIdentity.Update(shared with { PasswordHash = upgradedHash });
                    try { _store.Apply([Update("Users", S(user, "UserID"), D("Password", upgradedHash))]); }
                    catch { _adminIdentity.Update(shared); throw; }
                }
            }
        }
        else
        {
            user = Read("Users").FirstOrDefault(x => S(x, "Username").Equals(username, StringComparison.OrdinalIgnoreCase));
            authenticated = user is not null && S(user, "Status").Equals("Active", StringComparison.OrdinalIgnoreCase) &&
                            PasswordHasher.Verify(password, S(user, "Password"));
            if (authenticated && user is not null && PasswordHasher.NeedsUpgrade(S(user, "Password")))
            {
                string upgradedHash = PasswordHasher.Hash(password);
                _store.Apply([Update("Users", S(user, "UserID"), D("Password", upgradedHash))]);
            }
        }

        if (!authenticated || user is null)
        {
            int failures = _loginAttempts.TryGetValue(throttleKey, out var previous) ? previous.Failures + 1 : 1;
            _loginAttempts[throttleKey] = (failures, failures >= MaxFailedLogins ? DateTime.UtcNow.Add(LoginLockout) : DateTime.MinValue);
            if (_loginAttempts.Count > 512)
            {
                foreach (var key in _loginAttempts.Where(x => x.Value.LockedUntil <= DateTime.UtcNow && x.Value.Failures >= MaxFailedLogins)
                             .Select(x => x.Key).Take(256).ToList()) _loginAttempts.Remove(key);
            }
            throw new UnauthorizedAccessException(failures >= MaxFailedLogins
                ? "Too many failed sign-in attempts. Try again in five minutes."
                : "The username or password is incorrect, or the account is disabled.");
        }

        _loginAttempts.Remove(throttleKey);
        _session = new SessionUser(S(user, "UserID"), S(user, "Username"), S(user, "FullName"), S(user, "Role").ToUpperInvariant());
        _lastActivity = DateTime.Now;
        _store.Apply([Audit("LOGIN", _session.UserID, "Successful sign-in", _session.Username)]);
        AutoBackupIfDue();
        return new { signedIn = true, user = new { username = _session.Username, fullName = _session.FullName, role = _session.Role } };
    }

    private object Dashboard(Dictionary<string, object?> p)
    {
        bool isStaff = _session!.Role.Equals("STAFF", StringComparison.OrdinalIgnoreCase);
        var products = Read("Products");
        var allSales = Read("Sales");
        var sales = isStaff
            ? allSales.Where(sale => S(sale, "UserID").Equals(_session!.UserID, StringComparison.OrdinalIgnoreCase)).ToList()
            : allSales;
        var saleLines = Read("SaleDetails");
        var purchases = Read("Purchases");
        var expenses = Read("Expenses");
        var categories = Read("Categories");
        var customers = Read("Customers");
        DateTime today = DateTime.Today;
        DateTime monthStart = new(today.Year, today.Month, 1);
        string period = V(p, "period").Trim().ToUpperInvariant();
        if (period is not ("TODAY" or "7D" or "30D" or "90D" or "MTD" or "LASTM" or "12M" or "YTD" or "ALL")) period = "12M";
        DateTime from = period switch
        {
            "TODAY" => today,
            "7D" => today.AddDays(-6),
            "30D" => today.AddDays(-29),
            "90D" => today.AddDays(-89),
            "MTD" => monthStart,
            "LASTM" => monthStart.AddMonths(-1),
            "YTD" => new DateTime(today.Year, 1, 1),
            "ALL" => sales.Select(x => DateOf(x, "SaleDate")).Where(x => x > DateTime.MinValue.AddDays(1)).DefaultIfEmpty(today.AddMonths(-11)).Min(),
            _ => monthStart.AddMonths(-11)
        };
        DateTime to = period == "LASTM" ? monthStart.AddDays(-1) : today;
        var periodSales = sales.Where(s => InRange(DateOf(s, "SaleDate"), from, to)).ToList();
        var periodSaleIds = periodSales.Select(x => S(x, "SaleID")).ToHashSet(StringComparer.OrdinalIgnoreCase);

        double revenueToday = SafeAggregate(sales.Where(s => DateOf(s, "SaleDate").Date == today).Select(s => N(s, "GrandTotal")));
        double revenueMonth = SafeAggregate(sales.Where(s => DateOf(s, "SaleDate") >= monthStart).Select(s => N(s, "GrandTotal")));
        double purchasesMonth = SafeAggregate(purchases.Where(s => DateOf(s, "PurchaseDate") >= monthStart).Select(s => N(s, "TotalCost")));
        double expenseMonth = SafeAggregate(expenses.Where(s => DateOf(s, "ExpenseDate") >= monthStart).Select(s => N(s, "Amount")));
        double expensesToday = SafeAggregate(expenses.Where(e => DateOf(e, "ExpenseDate").Date == today).Select(e => N(e, "Amount")));
        int low = products.Count(pr => S(pr, "Status") == "Active" && N(pr, "Stock") > 0 && N(pr, "Stock") <= N(pr, "MinStock"));
        int outOfStock = products.Count(pr => S(pr, "Status") == "Active" && N(pr, "Stock") <= 0);

        // Include categories referenced by products even if an older workbook
        // contains an orphan category label not present in tblCategories.
        var categoryNames = categories.Select(c => S(c, "CategoryName").Trim())
            .Concat(products.Select(product => S(product, "Category").Trim()))
            .Where(name => name.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        var byCategory = categoryNames.Select(categoryName => new
        {
            category = categoryName,
            stockUnits = SafeAggregate(products.Where(pr => S(pr, "Category").Equals(categoryName, StringComparison.OrdinalIgnoreCase)).Select(pr => N(pr, "Stock"))),
            stockValue = SafeAggregate(products.Where(pr => S(pr, "Category").Equals(categoryName, StringComparison.OrdinalIgnoreCase)).Select(pr => SafeProduct(N(pr, "Stock"), N(pr, "PurchasePrice"))))
        }).OrderByDescending(c => c.stockValue).ToList();

        var productCategory = products.Where(pr => S(pr, "ProductID").Length > 0)
            .GroupBy(pr => S(pr, "ProductID"), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => S(group.First(), "Category"), StringComparer.OrdinalIgnoreCase);
        var categoryRevenue = categoryNames.ToDictionary(name => name, _ => 0d, StringComparer.OrdinalIgnoreCase);
        var salesById = periodSales.Where(sale => S(sale, "SaleID").Length > 0)
            .GroupBy(sale => S(sale, "SaleID"), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
        foreach (var saleLineGroup in saleLines.Where(line => periodSaleIds.Contains(S(line, "SaleID")))
                     .GroupBy(line => S(line, "SaleID"), StringComparer.OrdinalIgnoreCase))
        {
            double lineNetTotal = SafeAggregate(saleLineGroup.Select(line => N(line, "Total")));
            double invoiceDiscount = salesById.TryGetValue(saleLineGroup.Key, out var saleHeader) ? N(saleHeader, "Discount") : 0d;
            foreach (var line in saleLineGroup)
            {
                string category = productCategory.GetValueOrDefault(S(line, "ProductID"), "");
                if (!categoryRevenue.ContainsKey(category)) continue;
                double lineAmount = N(line, "Total");
                double allocatedInvoiceDiscount = lineNetTotal > 0 ? SafeProduct(invoiceDiscount, lineAmount) / lineNetTotal : 0d;
                categoryRevenue[category] = SafeAggregate([categoryRevenue[category], SafeDifference(lineAmount, allocatedInvoiceDiscount)]);
            }
        }
        var categorySales = categoryNames.Select(categoryName => new
        {
            category = categoryName,
            revenue = Math.Round(categoryRevenue.GetValueOrDefault(categoryName), 2)
        }).OrderByDescending(c => c.revenue).ToList();

        var trend = new List<object>();
        if (period == "TODAY")
        {
            for (int hour = 0; hour < 24; hour++)
            {
                int bucketHour = hour;
                trend.Add(new { label = bucketHour.ToString("00", CultureInfo.InvariantCulture),
                    value = SafeAggregate(periodSales.Where(x => DateOf(x, "SaleDate").Hour == bucketHour).Select(x => N(x, "GrandTotal"))) });
            }
        }
        else if (period is "7D" or "30D" or "90D")
        {
            for (DateTime day = from.Date; day <= to.Date; day = day.AddDays(1))
            {
                var bucketDate = day;
                trend.Add(new { label = bucketDate.ToString("dd MMM", CultureInfo.InvariantCulture),
                    value = SafeAggregate(periodSales.Where(x => DateOf(x, "SaleDate").Date == bucketDate.Date).Select(x => N(x, "GrandTotal"))) });
            }
        }
        else
        {
            DateTime firstMonth = new(from.Year, from.Month, 1);
            DateTime lastMonth = new(to.Year, to.Month, 1);
            if (period == "ALL" && firstMonth < lastMonth.AddMonths(-119)) firstMonth = lastMonth.AddMonths(-119);
            for (DateTime month = firstMonth; month <= lastMonth; month = month.AddMonths(1))
            {
                var bucketMonth = month;
                trend.Add(new { label = bucketMonth.ToString("MMM yy", CultureInfo.InvariantCulture),
                    value = SafeAggregate(periodSales.Where(x => DateOf(x, "SaleDate").Year == bucketMonth.Year && DateOf(x, "SaleDate").Month == bucketMonth.Month).Select(x => N(x, "GrandTotal"))) });
                if (trend.Count >= 120) break;
            }
        }

        var recentSales = sales.OrderByDescending(s => DateOf(s, "SaleDate")).Take(8).Select(s =>
        {
            var customer = customers.FirstOrDefault(c => S(c, "CustomerID") == S(s, "CustomerID"));
            return new { saleId = S(s, "SaleID"), invoice = S(s, "InvoiceNo"), customer = customer is null ? "Walk-in" : S(customer, "CustomerName"),
                date = DateOf(s, "SaleDate").ToString("yyyy-MM-dd HH:mm"), total = isStaff ? 0d : N(s, "GrandTotal") };
        }).ToList();

        var lowRows = products.Where(pr => S(pr, "Status") == "Active" && N(pr, "Stock") <= N(pr, "MinStock"))
            .OrderBy(pr => N(pr, "Stock")).Take(8).Select(pr => new { product = S(pr, "ProductName"), category = S(pr, "Category"), stock = N(pr, "Stock"), min = N(pr, "MinStock"), status = N(pr, "Stock") <= 0 ? "OUT OF STOCK" : "LOW STOCK" }).ToList();
        double inventoryCost = SafeAggregate(products.Select(pr => SafeProduct(N(pr, "Stock"), N(pr, "PurchasePrice"))));
        double inventoryRetail = SafeAggregate(products.Select(pr => SafeProduct(N(pr, "Stock"), N(pr, "SellingPrice"))));
        var salesToday = sales.Where(sale => DateOf(sale, "SaleDate").Date == today).ToList();
        var todaySaleIds = salesToday.Select(sale => S(sale, "SaleID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        double grossProfitToday = SafeDifference(
            SafeAggregate(saleLines.Where(line => todaySaleIds.Contains(S(line, "SaleID")))
                .Select(line => SafeDifference(N(line, "Total"), SafeProduct(N(line, "Quantity"), N(line, "CostPrice"))))),
            SafeAggregate(salesToday.Select(sale => N(sale, "Discount"))));

        return new
        {
            period,
            periodLabel = period switch { "TODAY" => "Today", "7D" => "Last 7 days", "30D" => "Last 30 days", "90D" => "Last 90 days", "MTD" => "Month to date", "LASTM" => "Last month", "YTD" => "Year to date", "ALL" => "All time", _ => "Last 12 months" },
            stats = new
            {
                products = products.Count(pr => S(pr, "Status") == "Active"), stockUnits = SafeAggregate(products.Select(pr => N(pr, "Stock"))),
                lowStock = low, outOfStock, revenueToday = isStaff ? 0d : revenueToday,
                revenueMonth = isStaff ? 0d : revenueMonth,
                purchasesMonth = isStaff ? 0d : purchasesMonth,
                expenseMonth = isStaff ? 0d : expenseMonth,
                profitToday = isStaff ? 0d : SafeDifference(grossProfitToday, expensesToday),
                inventoryCost = isStaff ? 0d : inventoryCost,
                inventoryRetail = isStaff ? 0d : inventoryRetail
            },
            trend = isStaff ? Array.Empty<object>() : trend.ToArray(),
            byCategory = byCategory.Select(c => new { c.category, c.stockUnits, stockValue = isStaff ? 0d : c.stockValue }).ToList(),
            categorySales = isStaff ? Array.Empty<object>() : categorySales.Cast<object>().ToArray(),
            recentSales, lowRows,
            user = new { username = _session!.Username, role = _session.Role },
            settings = PublicSettings()
        };
    }

    private object TableList(Dictionary<string, object?> p)
    {
        string table = V(p, "table");
        if (!ImsSchema.Tables.ContainsKey(table)) throw new InvalidOperationException("That table is not available.");
        AuthorizeTableRead(table);
        var rows = Read(table);
        if (table.Equals("Sales", StringComparison.OrdinalIgnoreCase) && _session!.Role.Equals("STAFF", StringComparison.OrdinalIgnoreCase))
            rows = rows.Where(row => S(row, "UserID").Equals(_session.UserID, StringComparison.OrdinalIgnoreCase)).ToList();
        if (table.Equals("AuditLog", StringComparison.OrdinalIgnoreCase))
            rows = rows.OrderByDescending(row => DateOf(row, "LogDate"))
                .ThenByDescending(row => TimeSpan.TryParse(S(row, "LogTime"), CultureInfo.InvariantCulture, out var time) ? time : TimeSpan.Zero)
                .ToList();
        if (table == "Users") rows = rows.Select(row => row.Where(kv => !kv.Key.Equals("Password", StringComparison.OrdinalIgnoreCase))
            .ToDictionary(kv => kv.Key, kv => kv.Value, StringComparer.OrdinalIgnoreCase)).ToList();
        if (table == "Products" && _session!.Role == "STAFF") rows = rows.Select(row => row.Where(kv => !kv.Key.Equals("PurchasePrice", StringComparison.OrdinalIgnoreCase))
            .ToDictionary(kv => kv.Key, kv => kv.Value, StringComparer.OrdinalIgnoreCase)).ToList();
        string search = V(p, "search").Trim();
        if (search.Length > 0)
            rows = rows.Where(row => row.Any(kv => Convert.ToString(kv.Value, CultureInfo.InvariantCulture)?.Contains(search, StringComparison.OrdinalIgnoreCase) == true)).ToList();
        return new { table, rows };
    }

    private object SaveRecord(Dictionary<string, object?> p)
    {
        string table = V(p, "table");
        var row = Obj(p.GetValueOrDefault("row"));
        if (row.Count == 0) throw new InvalidOperationException("No record values were supplied.");
        string id = V(row, ImsSchema.Get(table).KeyColumn);
        var changes = new List<StoreMutation>();
        string action;

        switch (table)
        {
            case "Products":
                RequireRole("ADMIN", "MANAGER");
                ValidateProduct(row, id);
                if (id.Length == 0)
                {
                    id = NextId("PRD", "LastProductNo", changes);
                    row["ProductID"] = id;
                    row["CreatedDate"] = DateTime.Today;
                    row["Stock"] = Math.Max(0, N(row, "Stock"));
                    changes.Add(Insert("Products", Project(row, ImsSchema.Get(table).Columns)));
                    if (N(row, "Stock") > 0) AddStockMovement(changes, id, "OPENING", N(row, "Stock"), N(row, "Stock"), id);
                    action = "PRODUCT_CREATED";
                }
                else
                {
                    var old = Find("Products", id) ?? throw new InvalidOperationException("That product no longer exists.");
                    row["Stock"] = N(old, "Stock"); // stock is changed only through stock adjustment/purchases/sales.
                    row["CreatedDate"] = old.GetValueOrDefault("CreatedDate");
                    changes.Add(Update("Products", id, Project(row, ImsSchema.Get(table).Columns)));
                    action = "PRODUCT_UPDATED";
                }
                break;
            case "Categories":
                RequireRole("ADMIN", "MANAGER");
                string categoryName = V(row, "CategoryName").Trim();
                RequireText(categoryName, "Category name");
                if (Read("Categories").Any(x => S(x, "CategoryName").Equals(categoryName, StringComparison.OrdinalIgnoreCase) && S(x, "CategoryID") != id))
                    throw new InvalidOperationException("That category name already exists.");
                row["CategoryName"] = categoryName;
                if (id.Length == 0)
                {
                    id = NextId("CAT", "LastCategoryNo", changes); row["CategoryID"] = id;
                    changes.Add(Insert(table, Project(row, ImsSchema.Get(table).Columns))); action = "CATEGORY_CREATED";
                }
                else
                {
                    var oldCategory = Find(table, id) ?? throw new InvalidOperationException("Category not found.");
                    string oldName = S(oldCategory, "CategoryName");
                    changes.Add(Update(table, id, Project(row, ImsSchema.Get(table).Columns)));
                    if (!oldName.Equals(categoryName, StringComparison.OrdinalIgnoreCase))
                        foreach (var product in Read("Products").Where(x => S(x, "Category").Equals(oldName, StringComparison.OrdinalIgnoreCase)))
                            changes.Add(Update("Products", S(product, "ProductID"), D("Category", categoryName)));
                    action = "CATEGORY_UPDATED";
                }
                break;
            case "Customers":
                ValidateCustomer(row, id);
                if (id.Length == 0)
                {
                    id = NextId("CUS", "LastCustomerNo", changes); row["CustomerID"] = id;
                    row["TotalSpent"] = 0d; row["RegistrationDate"] = DateTime.Today;
                    changes.Add(Insert(table, Project(row, ImsSchema.Get(table).Columns))); action = "CUSTOMER_CREATED";
                }
                else
                {
                    if (id == "CUS-00000") throw new InvalidOperationException("The built-in Walk-in Customer cannot be changed.");
                    if (Find(table, id) is null) throw new InvalidOperationException("Customer not found.");
                    changes.Add(Update(table, id, Project(row, ["CustomerName", "Phone", "Email", "Address"]))); action = "CUSTOMER_UPDATED";
                }
                break;
            case "Suppliers":
                RequireRole("ADMIN", "MANAGER"); ValidateSupplier(row, id);
                if (id.Length == 0)
                {
                    id = NextId("SUP", "LastSupplierNo", changes); row["SupplierID"] = id;
                    row["TotalPurchases"] = 0d; row["CreatedDate"] = DateTime.Today;
                    changes.Add(Insert(table, Project(row, ImsSchema.Get(table).Columns))); action = "SUPPLIER_CREATED";
                }
                else { if (Find(table, id) is null) throw new InvalidOperationException("Supplier not found."); changes.Add(Update(table, id, Project(row, ["SupplierName", "ContactPerson", "Phone", "Email", "Address"]))); action = "SUPPLIER_UPDATED"; }
                break;
            case "Expenses":
                RequireRole("ADMIN", "MANAGER"); ValidateExpense(row);
                if (id.Length == 0)
                {
                    id = NextId("EXP", "LastExpenseNo", changes); row["ExpenseID"] = id;
                    row["UserID"] = _session!.UserID;
                    changes.Add(Insert(table, Project(row, ImsSchema.Get(table).Columns))); action = "EXPENSE_CREATED";
                }
                else { if (Find(table, id) is null) throw new InvalidOperationException("Expense not found."); changes.Add(Update(table, id, Project(row, ["ExpenseDate", "Category", "Description", "Amount"]))); action = "EXPENSE_UPDATED"; }
                break;
            default: throw new InvalidOperationException("This record type cannot be edited here.");
        }
        changes.Add(Audit(action, id, $"{table} record saved", _session!.Username));
        _store!.Apply(changes);
        return new { saved = true, id, table };
    }

    private object DeleteRecord(Dictionary<string, object?> p)
    {
        string table = V(p, "table"), id = V(p, "id");
        var changes = new List<StoreMutation>();
        switch (table)
        {
            case "Products":
                RequireRole("ADMIN");
                if (Read("SaleDetails").Any(x => S(x, "ProductID") == id) ||
                    Read("PurchaseDetails").Any(x => S(x, "ProductID") == id) ||
                    Read("Inventory").Any(x => S(x, "ProductID") == id))
                    throw new InvalidOperationException("This product has transaction or stock-movement history. Set its status to Inactive instead of deleting it.");
                break;
            case "Categories":
                RequireRole("ADMIN", "MANAGER");
                var category = Find(table, id) ?? throw new InvalidOperationException("Category not found.");
                if (Read("Products").Any(x => S(x, "Category").Equals(S(category, "CategoryName"), StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("Products still use this category. Move those products first.");
                break;
            case "Customers":
                if (id == "CUS-00000") throw new InvalidOperationException("The built-in Walk-in Customer cannot be deleted.");
                RequireRole("ADMIN");
                if (Read("Sales").Any(x => S(x, "CustomerID") == id)) throw new InvalidOperationException("This customer has sales history and cannot be deleted.");
                break;
            case "Suppliers":
                RequireRole("ADMIN", "MANAGER");
                if (Read("Products").Any(x => S(x, "SupplierID") == id) || Read("Purchases").Any(x => S(x, "SupplierID") == id))
                    throw new InvalidOperationException("This supplier is linked to products or purchase history and cannot be deleted.");
                break;
            case "Expenses": RequireRole("ADMIN", "MANAGER"); break;
            default: throw new InvalidOperationException("This record cannot be deleted here.");
        }
        if (Find(table, id) is null) throw new InvalidOperationException("Record not found.");
        changes.Add(Delete(table, id));
        changes.Add(Audit(table.ToUpperInvariant() + "_DELETED", id, $"{table} record deleted", _session!.Username));
        _store!.Apply(changes);
        return new { deleted = true };
    }

    private object SaveUser(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN");
        var row = Obj(p.GetValueOrDefault("row"));
        string id = V(row, "UserID").Trim();
        string username = V(row, "Username").Trim();
        string fullName = V(row, "FullName").Trim();
        string role = V(row, "Role").Trim().ToUpperInvariant();
        string status = V(row, "Status").Trim();
        string password = V(row, "Password");
        ValidateUsername(username);
        RequireText(fullName, "Full name");
        if (!new[] { "ADMIN", "MANAGER", "STAFF" }.Contains(role)) throw new InvalidOperationException("Choose ADMIN, MANAGER or STAFF as the role.");
        if (!new[] { "Active", "Disabled" }.Contains(status, StringComparer.OrdinalIgnoreCase)) throw new InvalidOperationException("Choose Active or Disabled as the account status.");
        status = status.Equals("Disabled", StringComparison.OrdinalIgnoreCase) ? "Disabled" : "Active";
        var users = Read("Users");
        if (users.Any(x => S(x, "Username").Equals(username, StringComparison.OrdinalIgnoreCase) && S(x, "UserID") != id))
            throw new InvalidOperationException("That username is already in use.");
        var changes = new List<StoreMutation>();
        if (id.Length == 0)
        {
            string? problem = PasswordHasher.PasswordPolicyError(password, username);
            if (problem is not null) throw new InvalidOperationException(problem);
            id = NextId("USR", "LastUserNo", changes);
            changes.Add(Insert("Users", D("UserID", id, "Username", username, "Password", PasswordHasher.Hash(password),
                "FullName", fullName, "Role", role, "Status", status, "CreatedDate", DateTime.Today)));
            changes.Add(Audit("USER_CREATED", id, $"Created {role} account {username}", _session!.Username));
        }
        else
        {
            var old = Find("Users", id) ?? throw new InvalidOperationException("User not found.");
            if (id == _session!.UserID && (role != S(old, "Role") || !status.Equals(S(old, "Status"), StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("You cannot change your own role or account status.");
            bool wasActiveAdmin = S(old, "Role") == "ADMIN" && S(old, "Status") == "Active";
            if (wasActiveAdmin && (role != "ADMIN" || status != "Active") && users.Count(x => S(x, "UserID") != id && S(x, "Role") == "ADMIN" && S(x, "Status") == "Active") == 0)
                throw new InvalidOperationException("There must always be at least one active administrator.");
            var update = D("FullName", fullName, "Role", role, "Status", status);
            if (password.Length > 0)
            {
                string? problem = PasswordHasher.PasswordPolicyError(password, username);
                if (problem is not null) throw new InvalidOperationException(problem);
                update["Password"] = PasswordHasher.Hash(password);
            }
            changes.Add(Update("Users", id, update));
            changes.Add(Audit("USER_UPDATED", id, $"Updated account {username}", _session.Username));

            var sharedAdmin = _adminIdentity.Get();
            if (sharedAdmin is not null && sharedAdmin.Username.Equals(S(old, "Username"), StringComparison.OrdinalIgnoreCase))
            {
                if (!username.Equals(sharedAdmin.Username, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The shared primary administrator username cannot be renamed from this screen. Keep it stable so the same credential works across connected databases.");
                if (role != "ADMIN" || status != "Active")
                    throw new InvalidOperationException("The shared primary administrator cannot be demoted or disabled. Create another administrator first, then contact your system owner to rotate the primary account.");

                var updatedIdentity = sharedAdmin with
                {
                    FullName = fullName,
                    PasswordHash = password.Length > 0 ? S(update, "Password") : sharedAdmin.PasswordHash
                };
                _adminIdentity.Update(updatedIdentity);
                try { _store!.Apply(changes); }
                catch { _adminIdentity.Update(sharedAdmin); throw; }
                _session = _session with { FullName = fullName };
                return new { saved = true, id, sharedAdmin = true };
            }
        }
        _store!.Apply(changes);
        return new { saved = true, id, sharedAdmin = false };
    }

    private object CompleteSale(Dictionary<string, object?> p)
    {
        var customerId = V(p, "customerId");
        var customer = Find("Customers", customerId) ?? throw new InvalidOperationException("Choose a valid customer.");
        var lines = ObjArray(p.GetValueOrDefault("lines"));
        if (lines.Count == 0) throw new InvalidOperationException("Add at least one product to the sale.");
        double invoiceDiscount = InputNumber(p.GetValueOrDefault("invoiceDiscount"), "Invoice discount", allowMissing: true);
        var products = Read("Products");
        var changes = new List<StoreMutation>();
        var prepared = new List<(Dictionary<string, object?> Product, double Qty, double Price, double Discount, double Total)>();
        var required = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
        double subtotal = 0;

        foreach (var line in lines)
        {
            string productId = V(line, "productId");
            var product = products.FirstOrDefault(x => S(x, "ProductID") == productId) ?? throw new InvalidOperationException($"Product {productId} no longer exists.");
            if (S(product, "Status") != "Active") throw new InvalidOperationException($"{S(product, "ProductName")} is inactive and cannot be sold.");
            double qty = InputNumber(line.GetValueOrDefault("quantity"), "Sale quantity");
            double price = InputNumber(line.GetValueOrDefault("price"), "Sale price");
            double discount = InputNumber(line.GetValueOrDefault("discount"), "Line discount", allowMissing: true);
            if (qty <= 0) throw new InvalidOperationException("Every sale quantity must be greater than zero.");
            if (price < 0) throw new InvalidOperationException("Sale price cannot be negative.");
            double lineGross = qty * price;
            if (!double.IsFinite(lineGross)) throw new InvalidOperationException("The sale line total is too large to calculate safely.");
            lineGross = Math.Round(lineGross, 2);
            if (discount < 0 || discount > lineGross) throw new InvalidOperationException($"The discount for {S(product, "ProductName")} is not valid.");
            double total = Math.Round(lineGross - discount, 2);
            subtotal += total;
            if (!double.IsFinite(subtotal)) throw new InvalidOperationException("The sale subtotal is too large to calculate safely.");
            required[productId] = required.GetValueOrDefault(productId) + qty;
            if (!double.IsFinite(required[productId])) throw new InvalidOperationException("The total quantity for a product is too large.");
            prepared.Add((product, qty, price, discount, total));
        }
        foreach (var pair in required)
        {
            var product = products.First(x => S(x, "ProductID") == pair.Key);
            if (pair.Value > N(product, "Stock")) throw new InvalidOperationException($"Insufficient stock for {S(product, "ProductName")}. Available: {N(product, "Stock"):0.####}.");
        }
        if (invoiceDiscount < 0 || invoiceDiscount > subtotal) throw new InvalidOperationException("Invoice discount cannot exceed the subtotal.");
        double taxRate = Math.Clamp(ParseDouble(Setting("TaxRate", "0")), 0, 100);
        double tax = Setting("TaxEnabled", "No").Equals("Yes", StringComparison.OrdinalIgnoreCase)
            ? Math.Round((subtotal - invoiceDiscount) * taxRate / 100d, 2) : 0;
        double grandTotal = Math.Round(subtotal - invoiceDiscount + tax, 2);
        if (!double.IsFinite(grandTotal) || grandTotal < 0) throw new InvalidOperationException("The sale total could not be calculated safely. Check the prices and discounts.");

        string saleId = NextId("SAL", "LastSaleNo", changes);
        string invoiceNo = NextId("INV", "LastInvoiceNo", changes);
        changes.Add(Insert("Sales", D("SaleID", saleId, "InvoiceNo", invoiceNo, "CustomerID", customerId,
            "SaleDate", DateTime.Now, "Subtotal", subtotal, "Discount", invoiceDiscount, "Tax", tax,
            "GrandTotal", grandTotal, "UserID", _session!.UserID)));

        var detailCounters = new Dictionary<string, int>();
        foreach (var entry in prepared)
        {
            string productId = S(entry.Product, "ProductID");
            string detailId = NextId("SDT", "LastSaleDetailNo", changes);
            changes.Add(Insert("SaleDetails", D("SaleDetailID", detailId, "SaleID", saleId, "ProductID", productId,
                "Quantity", entry.Qty, "Price", entry.Price, "CostPrice", N(entry.Product, "PurchasePrice"),
                "Discount", entry.Discount, "Total", entry.Total)));
            double currentStock = N(entry.Product, "Stock") - required[productId];
            // If the same SKU appears on multiple lines, apply the stock change only once.
            if (!detailCounters.ContainsKey(productId))
            {
                detailCounters[productId] = 1;
                changes.Add(Update("Products", productId, D("Stock", currentStock)));
                AddStockMovement(changes, productId, "SALE", -required[productId], currentStock, saleId);
            }
            else detailCounters[productId]++;
        }
        changes.Add(Update("Customers", customerId, D("TotalSpent", N(customer, "TotalSpent") + grandTotal)));
        changes.Add(Audit("SALE_COMPLETED", saleId, $"Invoice {invoiceNo}; total {grandTotal:0.00}", _session.Username));
        _store!.Apply(changes);
        return new { saleId, invoiceNo, subtotal, invoiceDiscount, tax, grandTotal, currency = Setting("CurrencySymbol", "Rs") };
    }

    private object InvoiceDetails(Dictionary<string, object?> p)
    {
        string saleId = V(p, "saleId");
        string invoiceNo = V(p, "invoiceNo");
        var sale = Read("Sales").FirstOrDefault(x =>
            (saleId.Length > 0 && S(x, "SaleID").Equals(saleId, StringComparison.OrdinalIgnoreCase)) ||
            (invoiceNo.Length > 0 && S(x, "InvoiceNo").Equals(invoiceNo, StringComparison.OrdinalIgnoreCase)))
            ?? throw new KeyNotFoundException("The requested invoice was not found.");
        if (_session!.Role.Equals("STAFF", StringComparison.OrdinalIgnoreCase) &&
            !S(sale, "UserID").Equals(_session.UserID, StringComparison.OrdinalIgnoreCase))
            throw new UnauthorizedAccessException("Staff can view only invoices they created.");
        var customer = Read("Customers").FirstOrDefault(x => S(x, "CustomerID") == S(sale, "CustomerID"));
        var cashier = Read("Users").FirstOrDefault(x => S(x, "UserID") == S(sale, "UserID"));
        var products = Read("Products").Where(x => S(x, "ProductID").Length > 0)
            .GroupBy(x => S(x, "ProductID"), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
        var lines = Read("SaleDetails").Where(x => S(x, "SaleID") == S(sale, "SaleID")).Select(line =>
        {
            string productId = S(line, "ProductID");
            string productName = products.TryGetValue(productId, out var product) ? S(product, "ProductName") : productId;
            return new { productId, productName, quantity = N(line, "Quantity"), price = N(line, "Price"), discount = N(line, "Discount"), total = N(line, "Total") };
        }).ToList();
        return new
        {
            saleId = S(sale, "SaleID"), invoiceNo = S(sale, "InvoiceNo"), date = DateOf(sale, "SaleDate").ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
            customer = customer is null ? "Walk-in Customer" : S(customer, "CustomerName"), customerPhone = customer is null ? "" : S(customer, "Phone"),
            subtotal = N(sale, "Subtotal"), discount = N(sale, "Discount"), tax = N(sale, "Tax"), grandTotal = N(sale, "GrandTotal"),
            cashier = cashier is null ? S(sale, "UserID") : (S(cashier, "FullName").Length > 0 ? S(cashier, "FullName") : S(cashier, "Username")), items = lines, shopName = Setting("ShopName", "My Retail Shop"),
            shopAddress = Setting("ShopAddress", ""), shopPhone = Setting("ShopPhone", ""), footer = Setting("InvoiceFooter", "Thank you for shopping with us!")
        };
    }

    private object CompletePurchase(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN", "MANAGER");
        string supplierId = V(p, "supplierId");
        var supplier = Find("Suppliers", supplierId) ?? throw new InvalidOperationException("Choose a valid supplier.");
        var lines = ObjArray(p.GetValueOrDefault("lines"));
        if (lines.Count == 0) throw new InvalidOperationException("Add at least one product to the purchase.");
        DateTime purchaseDate = RequiredInputDate(p.GetValueOrDefault("purchaseDate"), "Purchase date");
        if (purchaseDate.Date > DateTime.Today) throw new InvalidOperationException("The purchase date cannot be in the future.");
        var products = Read("Products");
        var changes = new List<StoreMutation>();
        var prepared = new List<(Dictionary<string, object?> Product, double Qty, double Cost)>();
        double grandTotal = 0;
        foreach (var line in lines)
        {
            string productId = V(line, "productId");
            var product = products.FirstOrDefault(x => S(x, "ProductID") == productId) ?? throw new InvalidOperationException($"Product {productId} no longer exists.");
            if (S(product, "Status") != "Active") throw new InvalidOperationException($"{S(product, "ProductName")} is inactive and cannot receive a purchase.");
            double qty = InputNumber(line.GetValueOrDefault("quantity"), "Purchase quantity");
            double cost = InputNumber(line.GetValueOrDefault("unitCost"), "Purchase unit cost");
            if (qty <= 0 || cost < 0) throw new InvalidOperationException("Purchase quantity must be greater than zero and cost cannot be negative.");
            double lineTotal = qty * cost;
            if (!double.IsFinite(lineTotal)) throw new InvalidOperationException("A purchase line total is too large to calculate safely.");
            prepared.Add((product, qty, cost));
            grandTotal += lineTotal;
            if (!double.IsFinite(grandTotal)) throw new InvalidOperationException("The purchase total is too large to calculate safely.");
        }
        string purchaseId = NextId("PUR", "LastPurchaseNo", changes);
        changes.Add(Insert("Purchases", D("PurchaseID", purchaseId, "SupplierID", supplierId,
            "PurchaseDate", purchaseDate, "TotalCost", grandTotal, "UserID", _session!.UserID)));
        var virtualStock = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in prepared)
        {
            string productId = S(item.Product, "ProductID");
            string detailId = NextId("PDT", "LastPurchaseDetailNo", changes);
            changes.Add(Insert("PurchaseDetails", D("PurchaseDetailID", detailId, "PurchaseID", purchaseId,
                "ProductID", productId, "Quantity", item.Qty, "PurchasePrice", item.Cost, "Total", item.Qty * item.Cost)));
            double before = virtualStock.GetValueOrDefault(productId, N(item.Product, "Stock"));
            double newStock = before + item.Qty;
            virtualStock[productId] = newStock;
            changes.Add(Update("Products", productId, D("Stock", newStock, "PurchasePrice", item.Cost)));
            AddStockMovement(changes, productId, "PURCHASE", item.Qty, newStock, purchaseId);
        }
        changes.Add(Update("Suppliers", supplierId, D("TotalPurchases", N(supplier, "TotalPurchases") + grandTotal)));
        changes.Add(Audit("PURCHASE_COMPLETED", purchaseId, $"Purchase total {grandTotal:0.00}", _session.Username));
        _store!.Apply(changes);
        return new { purchaseId, totalCost = grandTotal, currency = Setting("CurrencySymbol", "Rs") };
    }

    private object AdjustStock(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN", "MANAGER");
        string productId = V(p, "productId");
        var product = Find("Products", productId) ?? throw new InvalidOperationException("Product not found.");
        double counted = InputNumber(p.GetValueOrDefault("countedQuantity"), "Counted stock");
        if (counted < 0) throw new InvalidOperationException("Counted stock cannot be negative.");
        double current = N(product, "Stock");
        double difference = Math.Round(counted - current, 4);
        if (difference == 0) return new { adjusted = false, difference = 0 };
        string reason = V(p, "reason").Trim();
        string note = V(p, "note").Trim();
        if (reason.Length == 0) throw new InvalidOperationException("Choose a reason for the stock adjustment.");
        string reference = reason + (note.Length == 0 ? "" : ": " + note);
        var changes = new List<StoreMutation>
        {
            Update("Products", productId, D("Stock", counted))
        };
        AddStockMovement(changes, productId, "ADJUSTMENT", difference, counted, reference);
        changes.Add(Audit("STOCK_ADJUSTED", productId, $"Stock adjusted from {current} to {counted}. {reference}", _session!.Username));
        _store!.Apply(changes);
        return new { adjusted = true, difference, stockAfter = counted };
    }

    private object RunReport(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN", "MANAGER");
        string key = V(p, "key");
        DateTime from = ReadDate(p.GetValueOrDefault("from"), new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1)).Date;
        DateTime to = ReadDate(p.GetValueOrDefault("to"), DateTime.Today).Date;
        if (to < from) throw new InvalidOperationException("The end date must be on or after the start date.");
        var products = Read("Products"); var sales = Read("Sales"); var saleLines = Read("SaleDetails");
        var purchases = Read("Purchases"); var purchaseLines = Read("PurchaseDetails");
        var customers = Read("Customers"); var suppliers = Read("Suppliers"); var movements = Read("Inventory"); var expenses = Read("Expenses");
        var rows = new List<Dictionary<string, object?>>();
        string title;
        switch (key)
        {
            case "SALES_DAY": case "SALES_WEEK": case "SALES_MONTH": case "SALES_YEAR":
            {
                title = "Sales by period";
                var subset = sales.Where(s => InRange(DateOf(s, "SaleDate"), from, to)).ToList();
                string format = key == "SALES_DAY" ? "yyyy-MM-dd" : key == "SALES_WEEK" ? "yyyy-'W'ww" : key == "SALES_YEAR" ? "yyyy" : "yyyy-MM";
                rows = subset.GroupBy(s => PeriodKey(DateOf(s, "SaleDate"), key))
                    .OrderBy(g => g.Key).Select(g =>
                    {
                        var groupSaleIds = g.Select(x => S(x, "SaleID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
                        double lineDiscounts = saleLines.Where(line => groupSaleIds.Contains(S(line, "SaleID"))).Sum(line => N(line, "Discount"));
                        return D("Period", g.Key, "Transactions", g.Count(), "Revenue", g.Sum(x => N(x, "GrandTotal")),
                            "Discount", g.Sum(x => N(x, "Discount")) + lineDiscounts, "Tax", g.Sum(x => N(x, "Tax")));
                    }).ToList();
                break;
            }
            case "SALES_PRODUCT":
                title = "Sales by product";
                var productAgg = saleLines.Where(l => InRange(SaleDate(l, sales), from, to)).GroupBy(l => S(l, "ProductID"));
                rows = productAgg.Select(g => { var prod = products.FirstOrDefault(x => S(x, "ProductID") == g.Key); return D("Product", prod is null ? g.Key : S(prod, "ProductName"), "Units", g.Sum(x => N(x, "Quantity")), "Revenue", g.Sum(x => N(x, "Total"))); }).OrderByDescending(x => N(x, "Revenue")).ToList();
                break;
            case "SALES_CUSTOMER":
                title = "Sales by customer";
                rows = sales.Where(s => InRange(DateOf(s, "SaleDate"), from, to)).GroupBy(s => S(s, "CustomerID")).Select(g => { var c = customers.FirstOrDefault(x => S(x, "CustomerID") == g.Key); return D("Customer", c is null ? g.Key : S(c, "CustomerName"), "Transactions", g.Count(), "Revenue", g.Sum(x => N(x, "GrandTotal"))); }).OrderByDescending(x => N(x, "Revenue")).ToList();
                break;
            case "PUR_DAY": case "PUR_MONTH":
                title = "Purchases by period";
                rows = purchases.Where(s => InRange(DateOf(s, "PurchaseDate"), from, to)).GroupBy(s => PeriodKey(DateOf(s, "PurchaseDate"), key == "PUR_DAY" ? "SALES_DAY" : "SALES_MONTH"))
                    .OrderBy(g => g.Key).Select(g => D("Period", g.Key, "Purchases", g.Count(), "TotalCost", g.Sum(x => N(x, "TotalCost")))).ToList();
                break;
            case "PUR_SUPPLIER":
                title = "Purchases by supplier";
                rows = purchases.Where(s => InRange(DateOf(s, "PurchaseDate"), from, to)).GroupBy(s => S(s, "SupplierID")).Select(g => { var sup = suppliers.FirstOrDefault(x => S(x, "SupplierID") == g.Key); return D("Supplier", sup is null ? g.Key : S(sup, "SupplierName"), "Purchases", g.Count(), "TotalCost", g.Sum(x => N(x, "TotalCost"))); }).OrderByDescending(x => N(x, "TotalCost")).ToList();
                break;
            case "INV_CURRENT": case "INV_LOW": case "INV_OUT":
                title = key == "INV_LOW" ? "Low stock" : key == "INV_OUT" ? "Out of stock" : "Current inventory";
                rows = products.Where(x => key == "INV_CURRENT" || (key == "INV_LOW" && N(x, "Stock") > 0 && N(x, "Stock") <= N(x, "MinStock")) || (key == "INV_OUT" && N(x, "Stock") <= 0))
                    .OrderBy(x => S(x, "ProductName")).Select(x => D("ProductID", S(x, "ProductID"), "Product", S(x, "ProductName"), "Category", S(x, "Category"), "Stock", N(x, "Stock"), "MinStock", N(x, "MinStock"), "CostValue", N(x, "Stock") * N(x, "PurchasePrice"), "RetailValue", N(x, "Stock") * N(x, "SellingPrice"))).ToList();
                break;
            case "INV_MOVES":
                title = "Stock movement history";
                rows = movements.Where(m => InRange(DateOf(m, "MovementDate"), from, to)).OrderByDescending(m => DateOf(m, "MovementDate"))
                    .Select(m => { var prod = products.FirstOrDefault(x => S(x, "ProductID") == S(m, "ProductID")); return D("Date", DateOf(m, "MovementDate"), "Product", prod is null ? S(m, "ProductID") : S(prod, "ProductName"), "Type", S(m, "MovementType"), "QuantityChange", N(m, "Quantity"), "StockAfter", N(m, "StockAfter"), "Reference", S(m, "ReferenceID")); }).ToList();
                break;
            case "FIN_PL":
                title = "Profit and loss";
                var periodSales = sales.Where(x => InRange(DateOf(x, "SaleDate"), from, to)).ToList();
                var periodSaleIds = periodSales.Select(x => S(x, "SaleID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
                double revenue = periodSales.Sum(x => N(x, "GrandTotal") - N(x, "Tax"));
                double cogs = saleLines.Where(x => periodSaleIds.Contains(S(x, "SaleID"))).Sum(x => N(x, "Quantity") * N(x, "CostPrice"));
                double discounts = periodSales.Sum(x => N(x, "Discount")) + saleLines.Where(x => periodSaleIds.Contains(S(x, "SaleID"))).Sum(x => N(x, "Discount"));
                double expenseTotal = expenses.Where(x => InRange(DateOf(x, "ExpenseDate"), from, to)).Sum(x => N(x, "Amount"));
                rows = [D("Line", "Net sales revenue (excluding tax; all discounts already deducted)", "Amount", revenue), D("Line", "Cost of goods sold", "Amount", -cogs), D("Line", "Gross profit", "Amount", revenue - cogs), D("Line", "All discounts (memo; already reflected in net sales)", "Amount", discounts), D("Line", "Operating expenses", "Amount", -expenseTotal), D("Line", "Net operating result", "Amount", revenue - cogs - expenseTotal)];
                break;
            default: throw new InvalidOperationException("Choose one of the available report types.");
        }
        return new { title, from = from.ToString("yyyy-MM-dd"), to = to.ToString("yyyy-MM-dd"), count = rows.Count, rows };
    }

    private object SaveSettings(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN");
        var settings = Obj(p.GetValueOrDefault("values"));
        string[] allowed = ["ShopName", "ShopAddress", "ShopPhone", "CurrencySymbol", "TaxEnabled", "TaxRate", "AutoBackup", "InvoiceFooter"];
        var mutations = new List<StoreMutation>();
        foreach (string key in allowed)
        {
            if (!settings.TryGetValue(key, out var value)) continue;
            if (key == "TaxRate" && (Dbl(value) < 0 || Dbl(value) > 100)) throw new InvalidOperationException("Tax rate must be between 0 and 100 percent.");
            UpsertSetting(mutations, key, Convert.ToString(value, CultureInfo.InvariantCulture) ?? "");
        }
        mutations.Add(Audit("SETTINGS_UPDATED", "", "Application settings updated", _session!.Username));
        _store!.Apply(mutations);
        return new { saved = true, settings = PublicSettings() };
    }

    private object ChangePassword(Dictionary<string, object?> p)
    {
        string current = V(p, "currentPassword"), next = V(p, "newPassword");
        var user = Find("Users", _session!.UserID) ?? throw new InvalidOperationException("Your account could not be found.");
        var shared = _adminIdentity.Get();
        bool isSharedAdmin = shared is not null && shared.Username.Equals(_session.Username, StringComparison.OrdinalIgnoreCase);
        string currentHash = isSharedAdmin ? shared!.PasswordHash : S(user, "Password");
        if (!PasswordHasher.Verify(current, currentHash)) throw new InvalidOperationException("Your current password is not correct.");
        string? problem = PasswordHasher.PasswordPolicyError(next, _session.Username);
        if (problem is not null) throw new InvalidOperationException(problem);
        if (PasswordHasher.Verify(next, currentHash)) throw new InvalidOperationException("Choose a different password from your current one.");

        string newHash = PasswordHasher.Hash(next);
        var changes = new List<StoreMutation>
        {
            Update("Users", _session.UserID, D("Password", newHash)),
            Audit("PASSWORD_CHANGED", _session.UserID, "User changed own password", _session.Username)
        };
        if (isSharedAdmin)
        {
            _adminIdentity.Update(shared! with { PasswordHash = newHash });
            try { _store!.Apply(changes); }
            catch { _adminIdentity.Update(shared!); throw; }
        }
        else
        {
            _store!.Apply(changes);
        }
        return new { changed = true, sharedAcrossDataSources = isSharedAdmin };
    }

    private object CreateBackup()
    {
        RequireRole("ADMIN", "MANAGER");
        string folder = BackupFolderPath();
        string path = _store!.CreateBackup(folder);
        var changes = new List<StoreMutation>();
        UpsertSetting(changes, "LastBackupDate", DateTime.Today.ToString("yyyyMMdd", CultureInfo.InvariantCulture));
        changes.Add(Audit("BACKUP_CREATED", "", Path.GetFileName(path), _session!.Username));
        _store.Apply(changes);
        return new { created = true, path };
    }

    private string BackupFolderPath()
    {
        string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "IMS Backups");
        Directory.CreateDirectory(folder);
        return folder;
    }

    private void AutoBackupIfDue()
    {
        if (_session is null || !new[] { "ADMIN", "MANAGER" }.Contains(_session.Role, StringComparer.OrdinalIgnoreCase)) return;
        if (!Setting("AutoBackup", "Yes").Equals("Yes", StringComparison.OrdinalIgnoreCase)) return;
        string today = DateTime.Today.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        if (Setting("LastBackupDate", "").Equals(today, StringComparison.Ordinal)) return;
        try
        {
            string path = _store!.CreateBackup(BackupFolderPath());
            var changes = new List<StoreMutation>();
            UpsertSetting(changes, "LastBackupDate", today);
            changes.Add(Audit("AUTO_BACKUP_CREATED", "", Path.GetFileName(path), _session.Username));
            _store.Apply(changes);
        }
        catch (Exception ex)
        {
            try { _store!.Apply([Audit("AUTO_BACKUP_FAILED", "", ex.GetType().Name + ": " + ex.Message, _session.Username)]); }
            catch { /* A backup failure must never lock out a valid login. */ }
        }
    }

    private object ListBackups()
    {
        RequireRole("ADMIN", "MANAGER");
        string folder = BackupFolderPath();
        var backups = Directory.EnumerateFiles(folder)
            .Where(path => Path.GetFileName(path).StartsWith("IMS_Excel_", StringComparison.OrdinalIgnoreCase) ||
                           Path.GetFileName(path).StartsWith("IMS_SQLite_", StringComparison.OrdinalIgnoreCase))
            .Select(path => new FileInfo(path))
            .OrderByDescending(file => file.LastWriteTimeUtc)
            .Take(100)
            .Select(file => new { name = file.Name, modified = file.LastWriteTime.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
                sizeBytes = file.Length, sizeLabel = file.Length >= 1_048_576 ? (file.Length / 1_048_576d).ToString("0.0", CultureInfo.InvariantCulture) + " MB" : Math.Max(1, file.Length / 1024).ToString(CultureInfo.InvariantCulture) + " KB" })
            .ToList();
        return new { folder, backups };
    }

    private object DeleteBackup(Dictionary<string, object?> p)
    {
        RequireRole("ADMIN");
        string name = V(p, "name");
        if (name.Length == 0 || !string.Equals(name, Path.GetFileName(name), StringComparison.Ordinal) ||
            !(name.StartsWith("IMS_Excel_", StringComparison.OrdinalIgnoreCase) || name.StartsWith("IMS_SQLite_", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("That backup file name is not valid.");
        string path = Path.GetFullPath(Path.Combine(BackupFolderPath(), name));
        if (!path.StartsWith(Path.GetFullPath(BackupFolderPath()) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
            throw new UnauthorizedAccessException("The backup path is outside the backup folder.");
        if (!File.Exists(path)) throw new FileNotFoundException("That backup no longer exists.");
        File.Delete(path);
        _store!.Apply([Audit("BACKUP_DELETED", "", name, _session!.Username)]);
        return new { deleted = true, name };
    }

    private object HealthCheck()
    {
        RequireRole("ADMIN");
        var issues = new List<string>();
        var products = Read("Products");
        var ids = products.Select(p => S(p, "ProductID")).ToList();
        if (ids.Count != ids.Distinct(StringComparer.OrdinalIgnoreCase).Count()) issues.Add("Duplicate product IDs found.");
        foreach (var p in products)
        {
            if (N(p, "Stock") < 0) issues.Add($"Negative stock: {S(p, "ProductName")}.");
            if (N(p, "PurchasePrice") < 0 || N(p, "SellingPrice") < 0) issues.Add($"Negative price: {S(p, "ProductName")}.");
        }
        var users = Read("Users");
        if (!users.Any(u => S(u, "Role").Equals("ADMIN", StringComparison.OrdinalIgnoreCase) && S(u, "Status").Equals("Active", StringComparison.OrdinalIgnoreCase))) issues.Add("No active administrator account exists.");
        if (users.Where(u => S(u, "Username").Length > 0).GroupBy(u => S(u, "Username"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate usernames found.");
        if (products.Where(pr => S(pr, "Barcode").Length > 0).GroupBy(pr => S(pr, "Barcode"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate product barcodes found.");
        var categories = Read("Categories");
        if (categories.Where(c => S(c, "CategoryName").Length > 0).GroupBy(c => S(c, "CategoryName"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate category names found; category graphs will use one label per name until corrected.");
        var customers = Read("Customers");
        var suppliers = Read("Suppliers");
        var sales = Read("Sales");
        var purchases = Read("Purchases");
        if (sales.Where(x => S(x, "SaleID").Length > 0).GroupBy(x => S(x, "SaleID"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate sale IDs found.");
        if (sales.Where(x => S(x, "InvoiceNo").Length > 0).GroupBy(x => S(x, "InvoiceNo"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate invoice numbers found.");
        if (purchases.Where(x => S(x, "PurchaseID").Length > 0).GroupBy(x => S(x, "PurchaseID"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate purchase IDs found.");
        if (customers.Where(x => S(x, "CustomerID").Length > 0).GroupBy(x => S(x, "CustomerID"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate customer IDs found.");
        if (suppliers.Where(x => S(x, "SupplierID").Length > 0).GroupBy(x => S(x, "SupplierID"), StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1)) issues.Add("Duplicate supplier IDs found.");
        var productIds = products.Select(pr => S(pr, "ProductID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var customerIds = customers.Select(x => S(x, "CustomerID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var supplierIds = suppliers.Select(x => S(x, "SupplierID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var userIds = users.Select(x => S(x, "UserID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var saleIds = sales.Select(s => S(s, "SaleID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var sale in sales)
        {
            if (!customerIds.Contains(S(sale, "CustomerID"))) issues.Add($"Sale {S(sale, "SaleID")} refers to a missing customer.");
            if (!userIds.Contains(S(sale, "UserID"))) issues.Add($"Sale {S(sale, "SaleID")} refers to a missing user.");
        }
        foreach (var line in Read("SaleDetails"))
        {
            if (!saleIds.Contains(S(line, "SaleID"))) issues.Add($"Sale detail {S(line, "SaleDetailID")} has no sale header.");
            if (!productIds.Contains(S(line, "ProductID"))) issues.Add($"Sale detail {S(line, "SaleDetailID")} refers to a missing product.");
        }
        var purchaseIds = purchases.Select(s => S(s, "PurchaseID")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var purchase in purchases)
        {
            if (!supplierIds.Contains(S(purchase, "SupplierID"))) issues.Add($"Purchase {S(purchase, "PurchaseID")} refers to a missing supplier.");
            if (!userIds.Contains(S(purchase, "UserID"))) issues.Add($"Purchase {S(purchase, "PurchaseID")} refers to a missing user.");
        }
        foreach (var line in Read("PurchaseDetails"))
        {
            if (!purchaseIds.Contains(S(line, "PurchaseID"))) issues.Add($"Purchase detail {S(line, "PurchaseDetailID")} has no purchase header.");
            if (!productIds.Contains(S(line, "ProductID"))) issues.Add($"Purchase detail {S(line, "PurchaseDetailID")} refers to a missing product.");
        }
        var categoryNames = categories.Select(c => S(c, "CategoryName")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var product in products) if (S(product, "Category").Length > 0 && !categoryNames.Contains(S(product, "Category"))) issues.Add($"Product {S(product, "ProductID")} refers to a missing category.");
        var changes = new List<StoreMutation> { Audit("HEALTH_CHECK", "", $"Health check completed; {issues.Count} issue(s)", _session!.Username) };
        _store!.Apply(changes);
        return new { healthy = issues.Count == 0, issueCount = issues.Count, issues };
    }

    private object ExportCsv(Dictionary<string, object?> p)
    {
        string table = V(p, "table");
        AuthorizeTableRead(table);
        if (table.Equals("Users", StringComparison.OrdinalIgnoreCase))
            throw new UnauthorizedAccessException("User-account exports are disabled to protect account credentials.");
        var rows = Read(table);
        if (table.Equals("Sales", StringComparison.OrdinalIgnoreCase) && _session!.Role.Equals("STAFF", StringComparison.OrdinalIgnoreCase))
            rows = rows.Where(row => S(row, "UserID").Equals(_session.UserID, StringComparison.OrdinalIgnoreCase)).ToList();
        if (table == "Products" && _session!.Role == "STAFF")
            rows = rows.Select(row => row.Where(kv => !kv.Key.Equals("PurchasePrice", StringComparison.OrdinalIgnoreCase))
                .ToDictionary(kv => kv.Key, kv => kv.Value, StringComparer.OrdinalIgnoreCase)).ToList();
        var cols = ImsSchema.Get(table).Columns.Where(c => !(table == "Products" && _session!.Role == "STAFF" && c.Equals("PurchasePrice", StringComparison.OrdinalIgnoreCase))).ToArray();
        string csv = string.Join(",", cols.Select(Csv)) + "\r\n" + string.Join("\r\n", rows.Select(r => string.Join(",", cols.Select(c => Csv(r.GetValueOrDefault(c))))));
        return new { fileName = table + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv", content = csv };
    }

    private void ValidateProduct(Dictionary<string, object?> row, string currentId)
    {
        RequireText(V(row, "ProductName"), "Product name");
        RequireText(V(row, "Category"), "Category");
        if (!Read("Categories").Any(c => S(c, "CategoryName").Equals(V(row, "Category").Trim(), StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Choose a category that exists in the Categories list.");
        if (N(row, "PurchasePrice") < 0 || N(row, "SellingPrice") < 0 || N(row, "MinStock") < 0 || N(row, "MaxStock") < 0 || N(row, "Stock") < 0)
            throw new InvalidOperationException("Prices and stock limits cannot be negative.");
        if (N(row, "MaxStock") > 0 && N(row, "MaxStock") < N(row, "MinStock")) throw new InvalidOperationException("Maximum stock cannot be lower than minimum stock.");
        string barcode = V(row, "Barcode").Trim();
        if (barcode.Length > 0 && Read("Products").Any(x => S(x, "Barcode") == barcode && S(x, "ProductID") != currentId))
            throw new InvalidOperationException("That barcode is already assigned to another product.");
        if (V(row, "SupplierID").Length > 0 && Find("Suppliers", V(row, "SupplierID")) is null) throw new InvalidOperationException("Choose an existing supplier.");
        row["Status"] = V(row, "Status").Equals("Inactive", StringComparison.OrdinalIgnoreCase) ? "Inactive" : "Active";
        if (V(row, "Unit").Length == 0) row["Unit"] = "pcs";
    }

    private void ValidateCustomer(Dictionary<string, object?> row, string currentId)
    {
        RequireText(V(row, "CustomerName"), "Customer name");
        string digits = new(V(row, "Phone").Where(char.IsDigit).ToArray());
        if (digits.Length > 0 && Read("Customers").Any(x => new string(S(x, "Phone").Where(char.IsDigit).ToArray()) == digits && S(x, "CustomerID") != currentId))
            throw new InvalidOperationException("That phone number is already used by another customer.");
    }

    private void ValidateSupplier(Dictionary<string, object?> row, string currentId)
    {
        RequireText(V(row, "SupplierName"), "Supplier name");
        if (Read("Suppliers").Any(x => S(x, "SupplierName").Equals(V(row, "SupplierName"), StringComparison.OrdinalIgnoreCase) && S(x, "SupplierID") != currentId))
            throw new InvalidOperationException("That supplier name already exists.");
    }

    private static void ValidateExpense(Dictionary<string, object?> row)
    {
        RequireText(V(row, "Category"), "Expense category");
        if (N(row, "Amount") <= 0) throw new InvalidOperationException("Expense amount must be greater than zero.");
        if (ReadDate(row.GetValueOrDefault("ExpenseDate"), DateTime.MinValue) == DateTime.MinValue) throw new InvalidOperationException("Enter a valid expense date.");
    }

    private static void ValidateUsername(string username)
    {
        if (username.Length < 3 || username.Length > 30 || !Regex.IsMatch(username, "^[A-Za-z0-9_.]+$"))
            throw new InvalidOperationException("Username must be 3–30 characters and use only letters, numbers, underscore or dot.");
    }

    private void AuthorizeTableRead(string table)
    {
        if (table is "Users" or "Settings" or "AuditLog") RequireRole("ADMIN");
        else if (table is "Suppliers" or "Expenses" or "Purchases" or "PurchaseDetails" or "SaleDetails" or "Inventory" or "Categories") RequireRole("ADMIN", "MANAGER");
    }

    private void RequireRole(params string[] roles)
    {
        RequireSession();
        if (!roles.Contains(_session!.Role, StringComparer.OrdinalIgnoreCase))
            throw new UnauthorizedAccessException("Your account does not have permission to perform this action.");
    }

    private void RequireSession()
    {
        if (!IsSessionValid())
        {
            _session = null;
            throw new UnauthorizedAccessException("Your session has expired. Please sign in again.");
        }
    }

    private bool IsSessionValid()
    {
        if (_session is null) return false;
        if (DateTime.Now - _lastActivity > SessionLifetime) { _session = null; return false; }
        return true;
    }

    private object PublicSettings() => new
    {
        ShopName = Setting("ShopName", "My Retail Shop"), ShopAddress = Setting("ShopAddress", "Main Street, Your City"),
        ShopPhone = Setting("ShopPhone", "0300-0000000"), CurrencySymbol = Setting("CurrencySymbol", "Rs."),
        TaxEnabled = Setting("TaxEnabled", "No"), TaxRate = Setting("TaxRate", "0"),
        AutoBackup = Setting("AutoBackup", "Yes"), InvoiceFooter = Setting("InvoiceFooter", "Thank you for shopping with us!")
    };

    private void AddStockMovement(List<StoreMutation> changes, string productId, string type, double quantity, double after, string reference)
    {
        string movementId = NextId("MOV", "LastMovementNo", changes);
        changes.Add(Insert("Inventory", D("MovementID", movementId, "MovementDate", DateTime.Now, "ProductID", productId,
            "MovementType", type, "Quantity", quantity, "StockAfter", after, "ReferenceID", reference, "UserID", _session?.UserID ?? "")));
    }

    private void UpsertSetting(List<StoreMutation> changes, string key, string value)
    {
        var staged = changes.LastOrDefault(x => x.Table == "Settings" &&
            (x.Key.Equals(key, StringComparison.OrdinalIgnoreCase) || S(x.Values, "SettingKey").Equals(key, StringComparison.OrdinalIgnoreCase)) &&
            x.Kind is MutationKind.Insert or MutationKind.Update);
        if (staged is not null)
        {
            staged.Values["SettingValue"] = value;
            return;
        }
        var existing = Find("Settings", key);
        if (existing is null) changes.Add(Insert("Settings", D("SettingKey", key, "SettingValue", value)));
        else changes.Add(Update("Settings", key, D("SettingValue", value)));
    }

    private string NextId(string prefix, string setting, List<StoreMutation> changes)
    {
        int last = int.TryParse(Setting(setting, "0"), out int number) ? number : 0;
        var staged = changes.LastOrDefault(x => x.Table == "Settings" &&
            (x.Key.Equals(setting, StringComparison.OrdinalIgnoreCase) || S(x.Values, "SettingKey").Equals(setting, StringComparison.OrdinalIgnoreCase)) &&
            x.Kind is MutationKind.Insert or MutationKind.Update);
        if (staged is not null && int.TryParse(Convert.ToString(staged.Values.GetValueOrDefault("SettingValue"), CultureInfo.InvariantCulture), out int stagedNumber))
            last = stagedNumber;
        last++;
        UpsertSetting(changes, setting, last.ToString(CultureInfo.InvariantCulture));
        return prefix + "-" + last.ToString("00000", CultureInfo.InvariantCulture);
    }

    private StoreMutation Audit(string action, string recordId, string description, string username)
        => Insert("AuditLog", D("LogDate", DateTime.Today, "LogTime", DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture),
            "Username", SafeCell(username), "Action", SafeCell(action), "RecordID", SafeCell(recordId), "Description", SafeCell(description)));

    private static string SafeCell(string value) => value.Length > 0 && "=+-@".Contains(value[0]) ? "'" + value : value;

    private List<Dictionary<string, object?>> Read(string table) => _store!.Read(table);
    private Dictionary<string, object?>? Find(string table, string key)
    {
        var def = ImsSchema.Get(table);
        return Read(table).FirstOrDefault(x => string.Equals(S(x, def.KeyColumn), key, StringComparison.OrdinalIgnoreCase));
    }
    private string Setting(string key, string fallback) => Read("Settings").FirstOrDefault(x => S(x, "SettingKey").Equals(key, StringComparison.OrdinalIgnoreCase)) is { } row ? S(row, "SettingValue") : fallback;
    private static StoreMutation Insert(string table, Dictionary<string, object?> values) => new(MutationKind.Insert, table, "", values);
    private static StoreMutation Update(string table, string key, Dictionary<string, object?> values) => new(MutationKind.Update, table, key, values);
    private static StoreMutation Delete(string table, string key) => new(MutationKind.Delete, table, key, new());

    private static Dictionary<string, object?> D(params object?[] values)
    {
        var result = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i + 1 < values.Length; i += 2) result[Convert.ToString(values[i], CultureInfo.InvariantCulture)!] = values[i + 1];
        return result;
    }
    private static Dictionary<string, object?> Project(Dictionary<string, object?> source, IEnumerable<string> columns)
    {
        var result = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach (var col in columns) if (source.TryGetValue(col, out var value)) result[col] = value;
        return result;
    }
    private static string S(Dictionary<string, object?> row, string key) => row.TryGetValue(key, out var v) ? Convert.ToString(v, CultureInfo.InvariantCulture) ?? "" : "";
    private static double N(Dictionary<string, object?> row, string key) => row.TryGetValue(key, out var value) ? Dbl(value) : 0;
    private static double SafeProduct(double left, double right)
    {
        double value = left * right;
        return double.IsFinite(value) ? value : 0d;
    }
    private static double SafeDifference(double left, double right)
    {
        double value = left - right;
        return double.IsFinite(value) ? value : 0d;
    }
    private static double SafeAggregate(IEnumerable<double> values)
    {
        double total = 0d;
        foreach (double value in values)
        {
            if (!double.IsFinite(value)) continue;
            double next = total + value;
            if (!double.IsFinite(next)) return 0d;
            total = next;
        }
        return total;
    }
    private static double Dbl(object? value)
    {
        if (value is null) return 0;
        return double.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Any,
            CultureInfo.InvariantCulture, out var parsed) && double.IsFinite(parsed) ? parsed : 0;
    }

    // Strict parsing is used for user-supplied transaction quantities/prices. Database
    // reads keep using Dbl() so one malformed historical cell can still be diagnosed by health checks.
    private static double InputNumber(object? value, string field, bool allowMissing = false)
    {
        string text = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";
        if (text.Length == 0)
        {
            if (allowMissing) return 0;
            throw new InvalidOperationException($"Enter a valid {field.ToLowerInvariant()}.");
        }
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) || !double.IsFinite(parsed))
            throw new InvalidOperationException($"Enter a valid finite number for {field.ToLowerInvariant()}.");
        return parsed;
    }

    private static DateTime RequiredInputDate(object? value, string field)
    {
        if (value is DateTime dateValue) return dateValue.Date;
        string text = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";
        if (DateTime.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var exact))
            return exact.Date;
        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var parsed))
            return parsed.Date;
        throw new InvalidOperationException($"Enter a valid {field.ToLowerInvariant()} in yyyy-mm-dd format.");
    }

    private static double ParseDouble(string value)
        => double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out var d) && double.IsFinite(d) ? d : 0;
    private static string V(Dictionary<string, object?> p, string key) => p.TryGetValue(key, out var value) ? Convert.ToString(value, CultureInfo.InvariantCulture) ?? "" : "";
    private static DateTime DateOf(Dictionary<string, object?> row, string key) => ReadDate(row.GetValueOrDefault(key), DateTime.MinValue);
    private static DateTime ReadDate(object? value, DateTime fallback)
    {
        if (value is DateTime dt) return dt;
        if (value is double oa) { try { return DateTime.FromOADate(oa); } catch { return fallback; } }
        if (DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var parsed)) return parsed;
        if (DateTime.TryParse(Convert.ToString(value, CultureInfo.CurrentCulture), out parsed)) return parsed;
        return fallback;
    }
    private static bool InRange(DateTime value, DateTime from, DateTime to) => value >= from.Date && value < to.Date.AddDays(1);
    private static DateTime SaleDate(Dictionary<string, object?> line, List<Dictionary<string, object?>> sales)
    {
        string saleId = S(line, "SaleID");
        return DateOf(sales.FirstOrDefault(x => S(x, "SaleID") == saleId) ?? new(), "SaleDate");
    }
    private static string PeriodKey(DateTime date, string key) => key switch
    {
        "SALES_DAY" => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        "SALES_WEEK" => ISOWeek.GetYear(date).ToString(CultureInfo.InvariantCulture) + "-W" + ISOWeek.GetWeekOfYear(date).ToString("00", CultureInfo.InvariantCulture),
        "SALES_YEAR" => date.ToString("yyyy", CultureInfo.InvariantCulture),
        _ => date.ToString("yyyy-MM", CultureInfo.InvariantCulture)
    };
    private static string Csv(object? value)
    {
        string text = value switch { null => "", DateTime dt => dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture), _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "" };
        if (value is string && text.Length > 0 && "=+-@\t\r".Contains(text[0])) text = "'" + text;
        return "\"" + text.Replace("\"", "\"\"") + "\"";
    }

    private static Dictionary<string, object?> Payload(JsonElement element) => Obj(element);
    private static Dictionary<string, object?> Obj(object? value)
    {
        if (value is Dictionary<string, object?> dict) return new Dictionary<string, object?>(dict, StringComparer.OrdinalIgnoreCase);
        if (value is JsonElement e && e.ValueKind == JsonValueKind.Object)
        {
            var result = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var prop in e.EnumerateObject()) result[prop.Name] = JsonValue(prop.Value);
            return result;
        }
        return new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
    }
    private static List<Dictionary<string, object?>> ObjArray(object? value)
    {
        if (value is JsonElement e && e.ValueKind == JsonValueKind.Array) return e.EnumerateArray().Select(x => Obj(x)).ToList();
        if (value is IEnumerable<Dictionary<string, object?>> list) return list.ToList();
        return [];
    }
    private static object? JsonValue(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.String => e.GetString(),
        JsonValueKind.Number => e.TryGetInt64(out long l) ? l : e.GetDouble(),
        JsonValueKind.True => true, JsonValueKind.False => false, JsonValueKind.Null => null,
        JsonValueKind.Object => Obj(e), JsonValueKind.Array => e.EnumerateArray().Select(JsonValue).ToList(), _ => null
    };
    private static void RequireText(string value, string field) { if (string.IsNullOrWhiteSpace(value)) throw new InvalidOperationException(field + " is required."); }

    public string CreateDataBridgeSnapshotJson()
    {
        lock (_gate)
        {
            RequireSession();
            RequireRole("ADMIN", "MANAGER");
            var snapshot = new Dictionary<string, List<Dictionary<string, object?>>>(StringComparer.OrdinalIgnoreCase);
            string[] allowedTables = ["Products", "Categories", "Suppliers", "Customers", "Sales", "SaleDetails", "Purchases", "PurchaseDetails", "Inventory", "Expenses"];
            foreach (string table in allowedTables)
            {
                var rows = Read(table);
                if (table == "Customers")
                {
                    rows = rows.Select(row => new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                    {
                        ["CustomerID"] = row.GetValueOrDefault("CustomerID"),
                        ["CustomerName"] = row.GetValueOrDefault("CustomerName"),
                        ["TotalSpent"] = row.GetValueOrDefault("TotalSpent")
                    }).ToList();
                }
                else if (table == "Suppliers")
                {
                    rows = rows.Select(row => new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                    {
                        ["SupplierID"] = row.GetValueOrDefault("SupplierID"),
                        ["SupplierName"] = row.GetValueOrDefault("SupplierName"),
                        ["TotalPurchases"] = row.GetValueOrDefault("TotalPurchases")
                    }).ToList();
                }
                snapshot[table] = rows;
            }
            return JsonSerializer.Serialize(new
            {
                createdAt = DateTimeOffset.Now,
                source = _store!.BackendName,
                tables = snapshot
            });
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            _session = null;
            _store?.Dispose();
            _store = null;
        }
    }
}
