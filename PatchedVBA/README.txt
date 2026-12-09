Legacy IMS VBA patch set

Contains updated frmSales, frmPurchase and frmAuditLog forms, their matching .frx resources, and updated modCustomers/modAudit modules.
Use only on a backup workbook. Follow docs/VBA-PATCH-INSTALL.md. Import each .frm beside its .frx, replace modules rather than duplicating them, then run Debug > Compile VBAProject and acceptance tests.

These are separate from the modern C# app; IMS Modern does not execute these VBA forms.
