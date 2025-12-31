using System;
using System.Collections.Generic;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Instrumentation.DataContract;
using Microsoft.SharePoint.Instrumentation.Utilities;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Audit.Schema.SLAPI.SharePoint;

public static class SPAuditLog
{
	internal sealed class SystemUpdateScope : IDisposable
	{
		private bool m_previousValue;

		private bool m_disposed;

		public SystemUpdateScope()
		{
			m_previousValue = SystemUpdateInScope;
			SystemUpdateInScope = true;
		}

		public void Dispose()
		{
			if (!m_disposed)
			{
				SystemUpdateInScope = m_previousValue;
				m_disposed = true;
				GC.SuppressFinalize(this);
			}
		}
	}

	internal sealed class SuppressActivityLoggingScope : IDisposable
	{
		private bool m_previousValue;

		private bool m_disposed;

		internal static SuppressActivityLoggingScope Create()
		{
			if (SPFarm.CheckFlag(ServerDebugFlags.DisableSuppressActivityLogging))
			{
				return null;
			}
			return new SuppressActivityLoggingScope();
		}

		internal SuppressActivityLoggingScope()
		{
			m_previousValue = ShouldSuppressActivityLogging;
			s_suppressActivityLogging = true;
		}

		public void Dispose()
		{
			if (!m_disposed)
			{
				s_suppressActivityLogging = m_previousValue;
				m_disposed = true;
				GC.SuppressFinalize(this);
			}
		}
	}

	private static readonly Guid zeroOrgId = Guid.Empty;

	internal static readonly string[] FileOperationPropertyKeys = new string[5] { "DocumentId", "SiteId", "WebTemplateId", "ParentFolderName", "Type" };

	private static string s_systemUpdateInScopeKey = "SPAuditLog.SystemUpdateInScope";

	[ThreadStatic]
	private static bool s_suppressActivityLogging;

	private static bool SystemUpdateInScope
	{
		get
		{
			object obj = SPThreadContext.Get(s_systemUpdateInScopeKey);
			if (obj == null || !(obj is bool))
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			SPThreadContext.Set(s_systemUpdateInScopeKey, value);
		}
	}

	public static bool Enabled
	{
		get
		{
			if (SPFarm.Local != null)
			{
				SPUsageDefinition sPUsageDefinition = (SPUsageDefinition)SPFarm.Local.GetObject(typeof(SPUnifiedAuditEntry).Name, SPFarm.Local.Id, typeof(SPSimpleUsageEventLog));
				if (sPUsageDefinition != null)
				{
					return sPUsageDefinition.Enabled;
				}
				ULS.SendTraceTag(17052579u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Medium, "SPFarm.Local's SPUnifiedAuditEntry SLAPI provider is null. Auditing disabled.");
				return false;
			}
			ULS.SendTraceTag(7967041u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "SPFarm.Local is null. Auditing disabled");
			return false;
		}
	}

	internal static bool ShouldSuppressActivityLogging => s_suppressActivityLogging;

	public static void WriteAudit(SharePointBaseAuditRecord auditData)
	{
		WriteAudit(auditData, null);
	}

	internal static void WriteAudit(SharePointBaseAuditRecord auditData, Dictionary<string, KeyValuePair<bool, string>> properties)
	{
		if (!Enabled)
		{
			return;
		}
		try
		{
			if (auditData == null)
			{
				return;
			}
			if (SystemUpdateInScope)
			{
				auditData.SetUserProperties("SHAREPOINT\\system", "S-1-0-0");
			}
			else if (SPGlobal.IsSPO)
			{
				if (IsSearchCrawler(auditData))
				{
					return;
				}
				SupressMicrosoftIdentityInfoIfPresent(auditData, ref properties);
			}
			WriteBaseAuditRecord(auditData, properties);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8766027u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Error in SPAuditLog.WriteAudit({0});Operation{1};Exception={2}", auditData, auditData.Operation, ex);
		}
	}

	private static bool UserIdContainsDomainUser(string userId)
	{
		if (string.IsNullOrEmpty(userId) || userId.IndexOf("\\", StringComparison.OrdinalIgnoreCase) == -1)
		{
			return false;
		}
		if (userId.IndexOf('@') >= 0)
		{
			ULS.SendTraceTag(8766028u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "UserId found with both \\ and @.");
			return false;
		}
		if (userId.Equals("SHAREPOINT\\system", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		return true;
	}

	private static bool UserIdIsSPOServiceAccount(string userId)
	{
		if (string.IsNullOrEmpty(userId))
		{
			return false;
		}
		int num = userId.IndexOf('\\') + 1;
		if (num < 1 || userId.Length <= num)
		{
			return false;
		}
		return userId[num] == '_';
	}

	private static bool IsSearchCrawler(SharePointBaseAuditRecord auditData)
	{
		if (!string.IsNullOrEmpty(auditData.UserAgent) && auditData.UserAgent.IndexOf("Mozilla/4.0 (compatible; MSIE 4.01; Windows NT; MS Search 6.0 Robot)", StringComparison.OrdinalIgnoreCase) >= 0)
		{
			if (UserIdIsSPOServiceAccount(auditData.UserId))
			{
				ULS.SendTraceTag(8766029u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Verbose, "Search crawler detected; auditing suppressed. Operation: {0} IP: {1}.", auditData.Operation, auditData.ClientIP);
				return true;
			}
			ULS.SendTraceTag(8766030u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.High, "Search crawler detected, but for non service account; auditing NOT suppressed. Operation: {0} IP: {1}.", auditData.Operation, auditData.ClientIP);
		}
		return false;
	}

	private static void SupressMicrosoftIdentityInfoIfPresent(SharePointBaseAuditRecord auditData, ref Dictionary<string, KeyValuePair<bool, string>> properties)
	{
		if (UserIdContainsDomainUser(auditData.UserId))
		{
			if (properties == null)
			{
				properties = new Dictionary<string, KeyValuePair<bool, string>>();
			}
			properties.Add("OperatorUserId", new KeyValuePair<bool, string>(key: true, auditData.UserId));
			properties.Add("OperatorUserKey", new KeyValuePair<bool, string>(key: true, auditData.UserKey));
			if (UserIdIsSPOServiceAccount(auditData.UserId))
			{
				auditData.SetUserProperties("Microsoft\\ServiceAccount", "S-1-0-0");
			}
			else
			{
				auditData.SetUserProperties("Microsoft\\ServiceOperator", "S-1-0-0");
			}
		}
	}

	public static void WriteBaseAuditRecord(AuditRecord auditData)
	{
		WriteBaseAuditRecord(auditData, null);
	}

	public static void WriteBaseAuditRecord(AuditRecord auditData, Dictionary<string, KeyValuePair<bool, string>> properties)
	{
		if (!Enabled)
		{
			return;
		}
		if (ShouldSkipRecord(auditData))
		{
			ULS.SendTraceTag(6882463u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "AuditRecord with empty OrganizationId is skipped. Operation: {0} IP: {1}.", auditData.Operation, auditData.ClientIP);
			return;
		}
		try
		{
			UnifiedAuditLog.WriteAuditRecord(auditData, delegate(BaseAuditRecord auditRecord, string jsonData)
			{
				AuditingEvent auditingEvent = new AuditingEvent
				{
					OrgId = auditRecord.OrganizationId.ToString(),
					UserKey = auditRecord.UserKey,
					Operation = auditRecord.Operation,
					Workload = auditRecord.RecordType.ToString(),
					SerializedAuditingRecord = jsonData
				};
				if (properties != null)
				{
					foreach (string key in properties.Keys)
					{
						KeyValuePair<bool, string> keyValuePair = properties[key];
						if (keyValuePair.Key)
						{
							auditingEvent.Properties.Add(key, new GeneralPii(keyValuePair.Value));
						}
						else
						{
							auditingEvent.Properties.Add(key, keyValuePair.Value);
						}
					}
				}
				SPRequestsProfiler.Local.AuditingEventRecordLogged();
				InstrumentationManager.LogToStream(auditingEvent);
				return true;
			});
		}
		catch (InvalidAuditOperationException ex)
		{
			ULS.SendTraceTag(6870483u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Invalid Audit Operation Exception;RecordType={0};Value={1};Operation={2}", ex.RecordType, ex.Value, auditData.Operation);
		}
		catch (ExpectedValueException ex2)
		{
			ULS.SendTraceTag(6870484u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Error in Auditing Schema Validation;Property={0};Operation={1}", ex2.PropertyName, auditData.Operation);
		}
		catch (InvalidEnumValueException ex3)
		{
			ULS.SendTraceTag(7096329u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Invalid UserType Exception;Property={0};Value={1};Operations={2}", ex3.PropertyName, ex3.Value, auditData.Operation);
		}
		catch (EnumStringValidationException ex4)
		{
			ULS.SendTraceTag(7422291u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Enum String Validation Exception;RecordType={0};Property={1};Value={2}", ex4.RecordType, ex4.Name, ex4.Value);
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(6316898u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Message=Error in SPAuditLog.WriteLogInternal({0});Operation{1};Exception={2}", auditData, auditData.Operation, ex5);
		}
	}

	private static bool ShouldSkipRecord(AuditRecord auditData)
	{
		if (SPGlobal.IsSPO)
		{
			_ = auditData.OrganizationId;
			return auditData.OrganizationId == zeroOrgId;
		}
		return false;
	}
}
