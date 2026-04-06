# Quick Reference Guide - Dynamic Import/Export

## ⚠️ **Important: OpenXML SDK Usage**

| Format | Uses OpenXML SDK? | Technology |
|--------|------------------|------------|
| `.xlsx` | ✅ YES | DocumentFormat.OpenXml |
| `.xls` | ❌ NO | SpreadsheetML XML (Excel 2003 XML format) |
| `.csv` | ❌ NO | Plain text parsing |

**Why?** OpenXML SDK only supports modern Office Open XML formats (.xlsx). Legacy binary .xls is not supported, so we use SpreadsheetML XML as a workaround (triggers Excel security warning).

**Recommendation:** Use `.xlsx` for production to avoid warnings and get full OpenXML SDK benefits.

---

## 🚀 Quick Start (5 Minutes)

### 1. Add Attributes to Your Entity
```csharp
using OpenXMlSDKCheck.Attributes;

public class Customer
{
    [ExcelColumn("Customer ID", 0, IncludeInImport = false)]
    public int Id { get; set; }
    
    [ExcelColumn("Full Name", 1)]
    public string Name { get; set; }
    
    [ExcelColumn("Email Address", 2)]
    public string Email { get; set; }
    
    [ExcelColumn("Account Balance", 3, Format = "C")]
    public decimal Balance { get; set; }
    
    [ExcelColumn("Registration Date", 4, Format = "d")]
    public DateTime CreatedDate { get; set; }
}
```

### 2. Create Services
```csharp
var excelService = new GenericExcelService<Customer>();
var csvService = new GenericCsvService<Customer>();
```

### 3. Export
```csharp
var customers = db.Customers.ToList();

// Export to Excel
byte[] xlsxBytes = excelService.ExportToXlsx(customers);
byte[] xlsBytes = excelService.ExportToXls(customers);

// Export to CSV
byte[] csvBytes = csvService.ExportToCsv(customers);

// Return as file download
return File(xlsxBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Customers.xlsx");
```

### 4. Import
```csharp
// Upload file
var customers = excelService.ImportFromXlsx(file.InputStream);

// Save to database
db.Customers.AddRange(customers);
db.SaveChanges();
```

---

## 📝 Attribute Reference

### ExcelColumnAttribute Parameters

| Parameter | Type | Default | Description | Example |
|-----------|------|---------|-------------|---------|
| `ColumnName` | string | Property name | Display name in header | `"Customer Name"` |
| `Order` | int | int.MaxValue | Column position (0-based) | `0`, `1`, `2` |
| `Format` | string | null | .NET format string | `"C"`, `"N2"`, `"d"` |
| `IncludeInImport` | bool | true | Include in imports | `false` for auto-generated IDs |
| `IncludeInExport` | bool | true | Include in exports | `false` for internal fields |

### Common Format Strings

| Format | Type | Output Example | Use Case |
|--------|------|----------------|----------|
| `"C"` | Currency | $1,234.56 | Prices, balances |
| `"N2"` | Number (2 decimals) | 1,234.56 | Percentages, rates |
| `"P"` | Percentage | 12.34% | Discounts, margins |
| `"d"` | Short Date | 1/15/2024 | Dates without time |
| `"yyyy-MM-dd"` | ISO Date | 2024-01-15 | Standard date format |
| `"HH:mm"` | Time | 14:30 | Time only |

---

## 🐛 Common Issues & Solutions

### Issue 1: "No data exported"
**Cause:** Properties missing `[ExcelColumn]` attribute OR `IncludeInExport = false`  
**Solution:** Add `[ExcelColumn]` to all properties you want to export

### Issue 2: "Column not found during import"
**Cause:** Column name in file doesn't match `ColumnName` or property name  
**Solution:** Matching is case-insensitive - check spelling

### Issue 3: "Excel shows format warning for .xls"
**Cause:** SpreadsheetML uses .xls extension (security warning)  
**Solution:** Click "Yes" to open - file is safe. Consider using `.xlsx` instead

### Issue 4: "Type conversion failed"
**Cause:** Invalid data in import file (e.g., text in numeric column)  
**Solution:** Currently skipped silently - add validation layer

### Issue 5: "Slow performance on large files"
**Cause:** In-memory processing, reflection overhead  
**Solution:** 
- Cache service instances
- Use background jobs for >10k rows
- Consider streaming import for >100k rows

---

## 📦 Files to Copy to Another Project

### Minimal Setup (4 Files)
```
YourProject/
├── Attributes/
│   └── ExcelColumnAttribute.cs              [Required]
└── Services/
    └── Generic/
        ├── IFileImportExportService.cs      [Required]
        ├── GenericExcelService.cs           [Required]
        └── GenericCsvService.cs             [Required]
```

### NuGet Package
```xml
<package id="DocumentFormat.OpenXml" version="2.20.0" />
```

### Assembly Reference (.NET Framework)
```xml
<Reference Include="WindowsBase" />
```

---

## 💡 Pro Tips

### Tip 1: Skip Auto-Generated IDs
```csharp
[ExcelColumn("ID", 0, IncludeInImport = false)]
public int Id { get; set; }
```

### Tip 2: Hide Internal Fields
```csharp
[ExcelColumn("Internal Code", IncludeInExport = false)]
public string InternalCode { get; set; }
```

### Tip 3: Custom Display Names
```csharp
[ExcelColumn("Customer Full Name", 1)]  // Shows as "Customer Full Name" in Excel
public string Name { get; set; }         // Property name is "Name"
```

### Tip 4: Currency Formatting
```csharp
[ExcelColumn("Price", Format = "C")]
public decimal Price { get; set; }  // Exports as "$1,234.56" or "₹1,234.56"
```

### Tip 5: Reuse Services (Performance)
```csharp
// ❌ BAD: Creates new service each time (slow)
for (int i = 0; i < 1000; i++)
{
    var service = new GenericExcelService<Product>();  // Reflection on every loop!
    var bytes = service.ExportToXlsx(data);
}

// ✅ GOOD: Reuse service instance
var service = new GenericExcelService<Product>();  // Reflection once
for (int i = 0; i < 1000; i++)
{
    var bytes = service.ExportToXlsx(data);
}
```

---

## 🎯 Decision Matrix

### Should I Use This Solution?

**Answer these questions:**

1. **Is it for internal/trusted users?**  
   ✅ YES → Good fit | ❌ NO → Add security hardening

2. **Are files < 100,000 rows?**  
   ✅ YES → Good fit | ❌ NO → Implement streaming

3. **Can processing take 1-5 seconds?**  
   ✅ YES → Good fit | ❌ NO → Not suitable

4. **Is data non-critical (can tolerate silent errors)?**  
   ✅ YES → Good fit | ❌ NO → Add validation layer

5. **Do you need simple data import/export only?**  
   ✅ YES → Perfect fit | ❌ NO → Use specialized library

**Score:**
- **5/5 YES:** ✅ Deploy now
- **4/5 YES:** ⚠️ Deploy with monitoring
- **3/5 YES:** ⚠️ Add enhancements first
- **≤2/5 YES:** 🔴 Reconsider or use different approach

---

## 📚 Additional Resources

### Further Reading
- [OpenXML SDK Documentation](https://docs.microsoft.com/en-us/office/open-xml/open-xml-sdk)
- [SpreadsheetML Format Specification](https://docs.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/)
- [Entity Framework Best Practices](https://docs.microsoft.com/en-us/ef/ef6/)

### Recommended Libraries for Enhancement
- **FluentValidation** - Data validation framework
- **Serilog** - Structured logging
- **Hangfire** - Background job processing
- **AutoMapper** - DTO mapping
- **Polly** - Resilience and retry policies

---

**Document Version:** 1.0  
**Intended Audience:** Developers, Technical Leads, Project Managers  
**Skill Level Required:** Intermediate C# / .NET
