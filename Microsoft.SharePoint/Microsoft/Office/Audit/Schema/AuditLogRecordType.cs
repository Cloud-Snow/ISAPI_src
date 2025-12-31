namespace Microsoft.Office.Audit.Schema;

public enum AuditLogRecordType
{
	ExchangeAdmin = 1,
	ExchangeItem,
	ExchangeItemGroup,
	SharePoint,
	SyntheticProbe,
	SharePointFileOperation,
	OneDrive,
	AzureActiveDirectory,
	AzureActiveDirectoryAccountLogon,
	DataCenterSecurityCmdlet,
	ComplianceDLPSharePoint
}
