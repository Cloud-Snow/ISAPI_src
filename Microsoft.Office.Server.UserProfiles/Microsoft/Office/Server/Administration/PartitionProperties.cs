using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Audit.Schema.SLAPI;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.Administration;

internal sealed class PartitionProperties
{
	internal const string SpsMySiteMicrofeedCtrlFeatureId = "DFA42479-9531-4BAF-8873-FC65B22C9BD4";

	private Microsoft.Office.Server.Administration.PartitionPropertiesCache m_PartitionPropertiesCache;

	private Guid m_PartitionID;

	private DateTime m_LastModifiedTime;

	private Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus m_featureCompatibility;

	private string m_CanonicalMySitePortalUrl;

	private string m_PreviousMySitePortalUrl;

	private string m_CanonicalSearchCenterUrl;

	private int m_PeopleResultsScope;

	private int m_DocumentResultsScope;

	private string m_MySiteEmailSenderName;

	private string m_SecondaryMySiteOwner;

	private string m_SynchronizationOU;

	private string m_SerializedUserAcl;

	private bool m_NewsFeedEnabled;

	private bool m_MigrateO14ActivitiesEnabled;

	private bool m_MySiteMicroblogEMailsEnabled;

	private bool m_MySitesPublicEnabled;

	private bool m_AccessDelegationOnMySiteCleanupEnabled;

	private string m_LangPacksApplied;

	private string m_SecondaryMySiteAdmin;

	private bool m_SecondaryMySiteAdminEnabled;

	private Dictionary<SPUrlZone, string> m_dictMySitePortalUrlsByZone = new Dictionary<SPUrlZone, string>();

	private static readonly Guid MySiteMicrofeedCtrlFeatureId = new Guid("DFA42479-9531-4BAF-8873-FC65B22C9BD4");

	private Dictionary<SPUrlZone, string> m_dictSearchCenterUrlsByZone = new Dictionary<SPUrlZone, string>();

	internal Guid PartitionID => m_PartitionID;

	private Guid ApplicationID => m_PartitionPropertiesCache.ApplicationID;

	internal string DbConnectionString { get; set; }

	internal bool IsUpaSchema { get; set; }

	internal string CanonicalMySitePortalUrl
	{
		get
		{
			return m_CanonicalMySitePortalUrl;
		}
		set
		{
			string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(value);
			if (!string.Equals(m_CanonicalMySitePortalUrl, text, StringComparison.Ordinal))
			{
				m_CanonicalMySitePortalUrl = text;
				CommitPartitionProperties();
				lock (m_dictMySitePortalUrlsByZone)
				{
					m_dictMySitePortalUrlsByZone.Clear();
				}
			}
		}
	}

	internal bool MySiteHostMicrofeedEnabled
	{
		get
		{
			if (MySiteHostCompatibilityLevel >= 15)
			{
				return MicrofeedCompatibilityStatus.FeatureActivationStatus;
			}
			if (!MicrofeedCompatibilityStatus.IsConfident)
			{
				return true;
			}
			return false;
		}
	}

	private Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus MicrofeedCompatibilityStatus
	{
		get
		{
			if (m_featureCompatibility == null || m_featureCompatibility.Expiration < DateTime.UtcNow)
			{
				if (m_featureCompatibility != null)
				{
					ULS.SendTraceTag(8245473u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MicrofeedCompatibilityStatus: Refreshing FeatureCompatibility status. Current Values: CompatibilityLevel={0}, FeatureEnabled={1}, IsConfident={2}", m_featureCompatibility.CompatibilityLevel, m_featureCompatibility.FeatureActivationStatus, m_featureCompatibility.IsConfident);
				}
				Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus featureCompatibilityStatus = Microsoft.Office.Server.UserProfiles.SPCrossFarmUtility.TryGetCompatibilityLevelAndFeatureActivationStatus(new Uri(CanonicalMySitePortalUrl), SPFeatureScope.Site, MySiteMicrofeedCtrlFeatureId, Microsoft.Office.Server.UserProfiles.SPCrossFarmUtility.DefaultRefreshTimeout);
				if (featureCompatibilityStatus.IsConfident || m_featureCompatibility == null)
				{
					m_featureCompatibility = featureCompatibilityStatus;
				}
				else
				{
					m_featureCompatibility.Expiration = DateTime.UtcNow.Add(Microsoft.Office.Server.UserProfiles.SPCrossFarmUtility.DefaultRefreshTimeout);
				}
			}
			return m_featureCompatibility;
		}
	}

	internal int MySiteHostCompatibilityLevel => MicrofeedCompatibilityStatus.CompatibilityLevel;

	internal string PreviousMySitePortalUrl
	{
		get
		{
			return m_PreviousMySitePortalUrl;
		}
		set
		{
			m_PreviousMySitePortalUrl = value;
			CommitPartitionProperties();
		}
	}

	internal string CanonicalSearchCenterUrl
	{
		get
		{
			return m_CanonicalSearchCenterUrl;
		}
		set
		{
			string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(value);
			if (!string.Equals(m_CanonicalSearchCenterUrl, text, StringComparison.Ordinal))
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.SearchCenterUrlSet, "CanonicalSearchCenterUrl", m_CanonicalSearchCenterUrl, text);
				}
				m_CanonicalSearchCenterUrl = text;
				CommitPartitionProperties();
				lock (m_dictSearchCenterUrlsByZone)
				{
					m_dictSearchCenterUrlsByZone.Clear();
				}
			}
		}
	}

	internal int PeopleResultsScope
	{
		get
		{
			return m_PeopleResultsScope;
		}
		set
		{
			if (m_PeopleResultsScope != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.PeopleResultsScopeSet, "PeopleResultsScope", m_PeopleResultsScope.ToString(CultureInfo.InvariantCulture.NumberFormat), value.ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				m_PeopleResultsScope = value;
				CommitPartitionProperties();
			}
		}
	}

	internal int DocumentResultsScope
	{
		get
		{
			return m_DocumentResultsScope;
		}
		set
		{
			if (m_DocumentResultsScope != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.DocumentsResultsScopeSet, "DocumentResultsScope", m_DocumentResultsScope.ToString(CultureInfo.InvariantCulture.NumberFormat), value.ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				m_DocumentResultsScope = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string MySiteEmailSenderName
	{
		get
		{
			return m_MySiteEmailSenderName;
		}
		set
		{
			if (!string.Equals(m_MySiteEmailSenderName, value, StringComparison.Ordinal))
			{
				m_MySiteEmailSenderName = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string SecondaryMySiteOwner
	{
		get
		{
			return m_SecondaryMySiteOwner;
		}
		set
		{
			if (!string.Equals(m_SecondaryMySiteOwner, value, StringComparison.Ordinal))
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.SecondaryMySiteOwnerSet, "SecondaryMySiteOwner", m_SecondaryMySiteOwner, value);
				}
				m_SecondaryMySiteOwner = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string SynchronizationOU
	{
		get
		{
			return m_SynchronizationOU;
		}
		set
		{
			if (!string.Equals(m_SynchronizationOU, value, StringComparison.Ordinal))
			{
				m_SynchronizationOU = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string SerializedUserAcl
	{
		get
		{
			return m_SerializedUserAcl;
		}
		set
		{
			if (!string.Equals(m_SerializedUserAcl, value, StringComparison.Ordinal))
			{
				m_SerializedUserAcl = value;
				CommitPartitionProperties();
			}
		}
	}

	internal bool MySiteMicroblogEMailsEnabled
	{
		get
		{
			return m_MySiteMicroblogEMailsEnabled;
		}
		set
		{
			if (m_MySiteMicroblogEMailsEnabled != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.MySiteMicroBlogEmailsEnabledSet, "MySiteMicroblogEMailsEnabled", m_MySiteMicroblogEMailsEnabled.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
				}
				m_MySiteMicroblogEMailsEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal bool MySitesPublicEnabled
	{
		get
		{
			return m_MySitesPublicEnabled;
		}
		set
		{
			if (m_MySitesPublicEnabled != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.MySitePublicEnabledSet, "MySitesPublicEnabled", m_MySitesPublicEnabled.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
				}
				m_MySitesPublicEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal bool AccessDelegationOnMySiteCleanupEnabled
	{
		get
		{
			return m_AccessDelegationOnMySiteCleanupEnabled;
		}
		set
		{
			if (m_AccessDelegationOnMySiteCleanupEnabled != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.AccessDelegationOnMySiteCleaneupEnabledSet, "AccessDelegationOnMySiteCleanupEnabled", m_AccessDelegationOnMySiteCleanupEnabled.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
				}
				m_AccessDelegationOnMySiteCleanupEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal bool NewsFeedEnabled
	{
		get
		{
			return m_NewsFeedEnabled;
		}
		set
		{
			if (m_NewsFeedEnabled != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.NewsFeedEnabledSet, "NewsFeedEnabled", m_NewsFeedEnabled.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
				}
				m_NewsFeedEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal bool MigrateO14ActivitiesEnabled
	{
		get
		{
			return m_MigrateO14ActivitiesEnabled;
		}
		set
		{
			if (m_MigrateO14ActivitiesEnabled != value)
			{
				if (SPAuditLog.Enabled)
				{
					AuditChangedProperty(SharePointAuditOperation.MigrateO14ActivitiesEnabledSet, "MigrateO14ActivitiesEnabled", m_MigrateO14ActivitiesEnabled.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
				}
				m_MigrateO14ActivitiesEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string LangPacksApplied
	{
		get
		{
			return m_LangPacksApplied;
		}
		set
		{
			if (!string.Equals(m_LangPacksApplied, value, StringComparison.Ordinal))
			{
				if (!string.IsNullOrEmpty(value))
				{
					m_LangPacksApplied = string.Intern(value);
				}
				else
				{
					m_LangPacksApplied = value;
				}
				CommitPartitionProperties();
			}
		}
	}

	internal bool SecondaryMySiteAdminEnabled
	{
		get
		{
			return m_SecondaryMySiteAdminEnabled;
		}
		set
		{
			if (m_SecondaryMySiteAdminEnabled != value)
			{
				m_SecondaryMySiteAdminEnabled = value;
				CommitPartitionProperties();
			}
		}
	}

	internal string SecondaryMySiteAdmin
	{
		get
		{
			return m_SecondaryMySiteAdmin;
		}
		set
		{
			if (!string.Equals(m_SecondaryMySiteAdmin, value, StringComparison.Ordinal))
			{
				m_SecondaryMySiteAdmin = value;
				CommitPartitionProperties();
			}
		}
	}

	internal PartitionProperties(Microsoft.Office.Server.Administration.PartitionPropertiesCache partitionPropertiesCache, Microsoft.Office.Server.Administration.PartitionPropertiesData p)
	{
		m_PartitionPropertiesCache = partitionPropertiesCache;
		m_PartitionID = p.m_PartitionID;
		m_LastModifiedTime = p.m_LastModifiedTime;
		m_CanonicalMySitePortalUrl = p.m_CanonicalMySitePortalUrl;
		m_PreviousMySitePortalUrl = p.m_PreviousMySitePortalUrl;
		m_CanonicalSearchCenterUrl = p.m_CanonicalSearchCenterUrl;
		m_PeopleResultsScope = p.m_PeopleResultsScope;
		m_DocumentResultsScope = p.m_DocumentResultsScope;
		m_MySiteEmailSenderName = p.m_MySiteEmailSenderName;
		m_SynchronizationOU = p.m_SynchronizationOU;
		m_SerializedUserAcl = p.m_SerializedUserAcl;
		m_SecondaryMySiteOwner = p.m_SecondaryMySiteOwner;
		m_NewsFeedEnabled = p.m_NewsFeedEnabled;
		m_MigrateO14ActivitiesEnabled = p.m_MigrateO14ActivitiesEnabled;
		m_MySiteMicroblogEMailsEnabled = p.m_MySiteMicroblogEMailsEnabled;
		m_MySitesPublicEnabled = p.m_MySitesPublicEnabled;
		m_AccessDelegationOnMySiteCleanupEnabled = p.m_AccessDelegationOnMySiteCleanupEnabled;
		m_LangPacksApplied = p.m_LangPacksApplied;
		m_SecondaryMySiteAdminEnabled = p.m_SecondaryMySiteAdminEnabled;
		m_SecondaryMySiteAdmin = p.m_SecondaryMySiteAdmin;
	}

	private void CommitPartitionProperties()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("UPA_CommitPartitionProperties", TaggingUtilities.ReserveTag(8245467u), TaggingUtilities.ReserveTag(8245468u), TaggingUtilities.ReserveTag(8245469u), SPLogType.Diagnostic);
		try
		{
			ULS.SendTraceTag(8245470u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Updating PartitionProperties of PartitionID '{0}' in UserProfileApplication '{1}'. Previous LastModifiedTime: {2}", PartitionID, ApplicationID, m_LastModifiedTime.ToString("o", CultureInfo.InvariantCulture));
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string schemaName;
				SqlSession sqlSession = m_PartitionPropertiesCache.GetSqlSession(DbConnectionString, IsUpaSchema, out schemaName);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(schemaName, "Admin_SetPartitionProperties_15");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
				SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
				sqlParameter.Direction = ParameterDirection.InputOutput;
				sqlParameter.Value = m_LastModifiedTime;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@canonicalMySitePortalUrl", SqlDbType.NVarChar, 2084).Value = m_CanonicalMySitePortalUrl;
				sqlCommand.Parameters.Add("@previousMySitePortalUrl", SqlDbType.NVarChar, 2084).Value = m_PreviousMySitePortalUrl;
				sqlCommand.Parameters.Add("@canonicalSearchCenterUrl", SqlDbType.NVarChar, 2084).Value = m_CanonicalSearchCenterUrl;
				sqlCommand.Parameters.Add("@peopleResultsScope", SqlDbType.Int).Value = m_PeopleResultsScope;
				sqlCommand.Parameters.Add("@documentResultsScope", SqlDbType.Int).Value = m_DocumentResultsScope;
				sqlCommand.Parameters.Add("@mySiteEmailSenderName", SqlDbType.NVarChar).Value = m_MySiteEmailSenderName;
				sqlCommand.Parameters.Add("@synchronizationOU", SqlDbType.NVarChar).Value = m_SynchronizationOU;
				sqlCommand.Parameters.Add("@serializedUserAcl", SqlDbType.NVarChar).Value = m_SerializedUserAcl;
				sqlCommand.Parameters.Add("@secondaryMySiteOwner", SqlDbType.NVarChar).Value = m_SecondaryMySiteOwner;
				sqlCommand.Parameters.Add("@newsFeedEnabled", SqlDbType.Bit).Value = m_NewsFeedEnabled;
				sqlCommand.Parameters.Add("@migrateO14ActivitiesEnabled", SqlDbType.Bit).Value = m_MigrateO14ActivitiesEnabled;
				sqlCommand.Parameters.Add("@mySiteMicroblogEMailsEnabled", SqlDbType.Bit).Value = m_MySiteMicroblogEMailsEnabled;
				sqlCommand.Parameters.Add("@mySitesPublicEnabled", SqlDbType.Bit).Value = m_MySitesPublicEnabled;
				sqlCommand.Parameters.Add("@accessDelegationOnMySiteCleanupEnabled", SqlDbType.Bit).Value = m_AccessDelegationOnMySiteCleanupEnabled;
				sqlCommand.Parameters.Add("@langPacksApplied", SqlDbType.NVarChar).Value = m_LangPacksApplied;
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.MySiteSecondaryAdmin))
				{
					sqlCommand.Parameters.Add("@secondaryMySiteAdminEnabled", SqlDbType.Bit).Value = m_SecondaryMySiteAdminEnabled;
					sqlCommand.Parameters.Add("@secondaryMySiteAdmin", SqlDbType.NVarChar).Value = m_SecondaryMySiteAdmin;
				}
				SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
				sqlParameter2.Direction = ParameterDirection.ReturnValue;
				sqlSession.ExecuteNonQuery(sqlCommand);
				DateTime lastModifiedTime = (DateTime)sqlParameter.Value;
				if ((int)sqlParameter2.Value != 0)
				{
					ULS.SendTraceTag(8245471u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Concurrency failure updating PartitionProperties of PartitionID '{0}' in UserProfileApplication '{1}'. Concurrent LastModifiedTime: {2}", ApplicationID, PartitionID, lastModifiedTime.ToString("o", CultureInfo.InvariantCulture));
					m_PartitionPropertiesCache.ClearPartitionProperties(m_PartitionID);
					throw new UpdatedConcurrencyException(StringResourceManager.GetString(LocStringId.UserProfileApplicationPartitionPropertiesUpdatedConcurrencyException));
				}
				m_LastModifiedTime = lastModifiedTime;
			}
			ULS.SendTraceTag(8245472u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Updated PartitionProperties of PartitionID '{0}' in UserProfileApplication '{1}'. Current LastModifiedTime: {2}", ApplicationID, PartitionID, m_LastModifiedTime.ToString("o", CultureInfo.InvariantCulture));
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	internal string GetMySitePortalUrl(SPUrlZone zone)
	{
		if (string.IsNullOrEmpty(CanonicalMySitePortalUrl))
		{
			return string.Empty;
		}
		string value = null;
		lock (m_dictMySitePortalUrlsByZone)
		{
			if (m_dictMySitePortalUrlsByZone.TryGetValue(zone, out value))
			{
				return value;
			}
			value = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(CanonicalMySitePortalUrl, zone);
			m_dictMySitePortalUrlsByZone.Add(zone, value);
			return value;
		}
	}

	internal string GetSearchCenterUrl(SPUrlZone zone)
	{
		if (string.IsNullOrEmpty(CanonicalSearchCenterUrl))
		{
			return null;
		}
		string value = null;
		lock (m_dictSearchCenterUrlsByZone)
		{
			if (m_dictSearchCenterUrlsByZone.TryGetValue(zone, out value))
			{
				return value;
			}
			value = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(CanonicalSearchCenterUrl, zone);
			m_dictSearchCenterUrlsByZone.Add(zone, value);
			return value;
		}
	}

	private static void AuditChangedProperty(SharePointAuditOperation auditEvent, string property, string oldValue, string newValue)
	{
		List<ModifiedProperty> list = new List<ModifiedProperty>();
		ModifiedProperty modifiedProperty = new ModifiedProperty();
		modifiedProperty.Name = property;
		modifiedProperty.OldValue = oldValue;
		modifiedProperty.NewValue = newValue;
		list.Add(modifiedProperty);
		SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
		sharePointAuditRecord.Operation = auditEvent.ToString();
		sharePointAuditRecord.ItemType = ItemType.Site.ToString();
		sharePointAuditRecord.ModifiedProperties = list;
		SPAuditLog.WriteAudit(sharePointAuditRecord);
	}
}
