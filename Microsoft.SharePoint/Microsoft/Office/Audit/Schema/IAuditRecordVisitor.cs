using Microsoft.Office.Audit.Schema.AzureActiveDirectory;
using Microsoft.Office.Audit.Schema.Compliance;
using Microsoft.Office.Audit.Schema.DataCenterSecurity;
using Microsoft.Office.Audit.Schema.ExchangeAdmin;
using Microsoft.Office.Audit.Schema.ExchangeMailbox;
using Microsoft.Office.Audit.Schema.Monitoring;
using Microsoft.Office.Audit.Schema.OneDrive;
using Microsoft.Office.Audit.Schema.SharePoint;

namespace Microsoft.Office.Audit.Schema;

public interface IAuditRecordVisitor
{
	void Visit(AuditRecord record);

	void Visit(AzureActiveDirectoryAuditRecord record);

	void Visit(AzureActiveDirectoryAccountLogonAuditRecord record);

	void Visit(ExchangeAdminAuditRecord record);

	void Visit(ExchangeMailboxAuditRecord record);

	void Visit(ExchangeMailboxAuditGroupRecord record);

	void Visit(DataCenterSecurityCmdletAuditRecord record);

	void Visit(SharePointAuditRecord record);

	void Visit(SharePointFileOperationAuditRecord record);

	void Visit(SyntheticProbeAuditRecord record);

	void Visit(OneDriveAuditRecord record);

	void Visit(ComplianceDLPSharePointAuditRecord record);
}
