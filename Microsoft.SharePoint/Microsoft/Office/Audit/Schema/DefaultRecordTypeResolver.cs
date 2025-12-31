using System;
using Microsoft.Office.Audit.Schema.AzureActiveDirectory;
using Microsoft.Office.Audit.Schema.DataCenterSecurity;
using Microsoft.Office.Audit.Schema.ExchangeAdmin;
using Microsoft.Office.Audit.Schema.ExchangeMailbox;
using Microsoft.Office.Audit.Schema.Monitoring;
using Microsoft.Office.Audit.Schema.OneDrive;
using Microsoft.Office.Audit.Schema.SharePoint;

namespace Microsoft.Office.Audit.Schema;

public class DefaultRecordTypeResolver : IRecordTypeResolver
{
	private static IRecordTypeResolver instance = new DefaultRecordTypeResolver();

	public static IRecordTypeResolver Instance => instance;

	public Type GetAuditRecordType(AuditLogRecordType recordType)
	{
		return recordType switch
		{
			AuditLogRecordType.AzureActiveDirectory => typeof(AzureActiveDirectoryAuditRecord), 
			AuditLogRecordType.AzureActiveDirectoryAccountLogon => typeof(AzureActiveDirectoryAccountLogonAuditRecord), 
			AuditLogRecordType.ExchangeAdmin => typeof(ExchangeAdminAuditRecord), 
			AuditLogRecordType.ExchangeItem => typeof(ExchangeMailboxAuditRecord), 
			AuditLogRecordType.ExchangeItemGroup => typeof(ExchangeMailboxAuditGroupRecord), 
			AuditLogRecordType.DataCenterSecurityCmdlet => typeof(DataCenterSecurityCmdletAuditRecord), 
			AuditLogRecordType.SharePoint => typeof(SharePointAuditRecord), 
			AuditLogRecordType.SyntheticProbe => typeof(SyntheticProbeAuditRecord), 
			AuditLogRecordType.SharePointFileOperation => typeof(SharePointFileOperationAuditRecord), 
			AuditLogRecordType.OneDrive => typeof(OneDriveAuditRecord), 
			_ => throw new ArgumentException("Invalid AuditLogRecordType: " + recordType, "recordType"), 
		};
	}
}
