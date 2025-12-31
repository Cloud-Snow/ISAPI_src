using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Utilities.Sql;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a content database in the Windows SharePoint Services deployment.</summary>
[Guid("3D4F5451-1735-48bb-B920-76C1EC240B1D")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPContentDatabase : SPDatabase, IDatabaseSnapshotRestore, IMigratable, ISPWorkItemHost
{
	private class SPDependantWebApplications : SPPersistedDependencyCollection<SPWebApplication>
	{
		public SPDependantWebApplications(SPContentDatabase database)
			: base((SPPersistedObject)database)
		{
		}
	}

	private enum RowSetColumns
	{
		Id,
		SubscriptionId,
		HostHeader,
		FullUrl,
		BitFlags,
		Restorable,
		DeletionTime,
		AppSiteDomainPrefix,
		SubscriptionName,
		AppSiteDomainId,
		SiteUrls,
		SourceSiteId
	}

	internal const int DefaultWarningSiteCount = 2000;

	internal const int DefaultMaxSiteCount = 5000;

	internal const int DefaultConcurrentSiteUpgradeSessionLimit = 10;

	internal const int PagingFeaturesNotUsed = -1;

	private const string c_sweepSyncChangeTokenKey = "_System_LastSweepSyncChangeToken";

	private const string c_profileSyncChangeTokenKey = "_System_LastProfileSyncChangeToken";

	private const string c_MembershipSyncChangeTokenKey = "_System_LastMembershipSyncChangeToken";

	private const string c_SkipOrphanCheckTimeKey = "_SkipOrphanCheck_Until_Time";

	private const string c_LogicalReadOnlyKey = "_LogicalReadOnly";

	private const string c_profileSyncTimeKey = "_System_LastProfileSyncTime";

	private const string c_languageAndRegionSyncTimeKey = "_System_LastLanguageAndRegionSyncTime";

	private const string c_StartDrainingtoAbs = "_start_draintoabs_TimerJob";

	private const string c_EnableNonContentDirectWriteToAbs = "_EnableDirectNonContentWriteToAbs";

	private const string c_EnableDirectWriteToAbs = "_EnableDirectWriteToAbs";

	private const string SavedCrawlTimeProperty = "_System_LastCrawlTime";

	private const string SavedChangeTokenProperty = "_System_LastChangeToken";

	private const string c_sDatabaseInformationCollectionId = "RbsCollectionId";

	private const string c_sDatabaseInformationProvider = "RbsProvider";

	private const string c_sDatabaseInformationRbsEnabled = "RbsEnabled";

	private const string sqlstrGetSites = "\r\n            IF (EXISTS (SELECT id FROM syscolumns\r\n                WHERE id = object_id(N'[dbo].[Sites]') AND\r\n                    name='SubscriptionId'))\r\n            BEGIN            \r\n                exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            ELSE IF (EXISTS (SELECT id FROM syscolumns\r\n                WHERE id = object_id(N'[dbo].[Sites]') AND\r\n                    name='SiteGroupId'))\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, S.SiteGroupId, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            ELSE\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, NULL, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            ";

	private const string sqlstrGetSitesRB = "\r\n            IF EXISTS (SELECT * FROM sysobjects WHERE id = object_id(N'[dbo].[AllSites]') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\n            BEGIN\r\n                IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='AppHostHeader'))\r\n                BEGIN\r\n                    IF @SiteIdParam is NULL\r\n                    BEGIN\r\n                        exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, S.AppHostHeader, NULL, NULL, NULL, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'\r\n                    END\r\n                    ELSE\r\n                    BEGIN\r\n                        exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, S.AppHostHeader, NULL, NULL, NULL, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam                    \r\n                    END\r\n                END\r\n                ELSE IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SubscriptionName'))\r\n                BEGIN\r\n                    IF @SiteIdParam is NULL\r\n                    BEGIN\r\n                        IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SiteUrls'))\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, S.SiteUrls, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'                    \r\n                        END\r\n                        ELSE\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'                    \r\n                        END\r\n                    END\r\n                    ELSE\r\n                    BEGIN\r\n                        IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SiteUrls'))\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, S.SiteUrls, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam\r\n                        END\r\n                        ELSE\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam\r\n                        END\r\n                    END\r\n                END\r\n                ELSE\r\n                BEGIN\r\n                    exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, NULL, NULL, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'\r\n                END\r\n            END\r\n            ELSE\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, NULL, NULL, NULL, NULL, NULL, NULL, NULL FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END                    \r\n            ";

	private const string sqlGradualDeleteSitesStr = "\r\n            DECLARE Delete_Sites_Cursor CURSOR LOCAL FAST_FORWARD READ_ONLY FOR\r\n            SELECT\r\n                GuidValue\r\n            FROM\r\n                @SiteIds\r\n            DECLARE @siteId UNIQUEIDENTIFIER\r\n            OPEN Delete_Sites_Cursor\r\n            FETCH NEXT FROM Delete_Sites_Cursor INTO @siteId;\r\n            WHILE @@FETCH_STATUS = 0\r\n            BEGIN\r\n                EXEC proc_DeleteSiteAsync @siteId, 0, 1\r\n                FETCH NEXT FROM Delete_Sites_Cursor INTO @siteId\r\n            END\r\n            CLOSE Delete_Sites_Cursor\r\n            DEALLOCATE Delete_Sites_Cursor";

	private const string cs_HighActivityLock = "HighActivityLock";

	private int m_nCurrentSiteCount = -1;

	private SPWebApplication m_WebApplication;

	private Guid m_DatabaseId = Guid.Empty;

	private string m_AlternateAccessMappingXml;

	private uint? m_ConcurrentSiteUpgradeSessionLimit;

	[Persisted(PersistedAttributeDemoteType.Demote)]
	private int m_nWarningSiteCount;

	[Persisted(PersistedAttributeDemoteType.Demote)]
	private int m_nMaximumSiteCount;

	[Persisted]
	private SPServiceInstance m_SearchServiceInstance;

	[Persisted]
	private SPTimerServiceInstance m_preferredTimerServiceInstance;

	[Persisted]
	private SPRemoteBlobStorageSettings m_rbsSettings;

	[Persisted]
	private DateTime m_restoredTimeForReplicaId;

	[Persisted]
	private DateTime m_restoredTime = DateTime.MinValue;

	[Persisted]
	private List<SPMaintenanceWindow> m_maintenanceWindows;

	[Persisted(PersistedAttributeDemoteType.Demote)]
	private SPContentDatabaseExtensionCollection m_databaseExtensions;

	[Persisted]
	private int m_PostRegisterFixupFlags;

	[Persisted]
	private bool m_InUpgradeSession;

	private bool m_IsAttachedToFarm = true;

	private bool m_ExistsInFarm = true;

	private int m_addFlags;

	private static string currentProcessUserName = null;

	private static string appPoolUserName = null;

	private static bool? m_ShouldUseDboAccount = null;

	private DateTime profileSyncTime = DateTime.MinValue;

	private SPSiteMasterManager m_SiteMasterManager;

	private static string sqlGetTenantAdminSites = "\r\n            IF (EXISTS (SELECT id FROM syscolumns\r\n                WHERE id = object_id(N'[dbo].[Sites]')))\r\n            BEGIN            \r\n                exec sp_executesql N'SELECT S.Id, S.BitFlags FROM Sites AS S WHERE S.BitFlags & " + 134217728u + " > 0'\r\n            END\r\n            ";

	private int g_WaitOfflineStatus = 5000;

	internal static bool ContentDBShouldUseDboAccount
	{
		get
		{
			if (!m_ShouldUseDboAccount.HasValue)
			{
				bool keyExists = false;
				Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
				{
					try
					{
						using (Registry.LocalMachine.OpenSubKey(SPUtilityInternal.VKEY_FPSEFarmCredentials, writable: true))
						{
							keyExists = true;
						}
					}
					catch (SecurityException)
					{
					}
				});
				ULS.SendTraceTag(4466832u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "SPDatabase.ShouldUseDboAccount(): return {0}", keyExists.ToString(CultureInfo.InvariantCulture));
				m_ShouldUseDboAccount = keyExists;
			}
			return m_ShouldUseDboAccount.Value;
		}
	}

	internal override bool ShouldUseDboAccount => ContentDBShouldUseDboAccount;

	internal int AddFlags
	{
		get
		{
			return m_addFlags;
		}
		set
		{
			m_addFlags = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsAttachedToFarm => m_IsAttachedToFarm;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ExistsInFarm => m_ExistsInFarm;

	/// <summary>Gets the name of the database server that contains the content database.</summary>
	/// <returns>A string that contains the name of the server.</returns>
	public new string Server => base.ServiceInstance.NormalizedDataSource;

	/// <summary>Gets or sets an instance of the search service that is associated with the content database.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPServiceInstance" /> object that represents the search service instance.</returns>
	public SPServiceInstance SearchServiceInstance
	{
		get
		{
			return m_SearchServiceInstance;
		}
		set
		{
			m_SearchServiceInstance = value;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPTimerServiceInstance" />.</returns>
	public SPTimerServiceInstance PreferredTimerServiceInstance
	{
		get
		{
			return m_preferredTimerServiceInstance;
		}
		set
		{
			m_preferredTimerServiceInstance = value;
		}
	}

	internal override SqlPartitionKey PartitionKey
	{
		get
		{
			SqlPartitionKey sqlPartitionKey = new SqlPartitionKey(Guid.Empty, Guid.Parse("FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF"));
			sqlPartitionKey.PartitionType = SqlPartitionType.Unspecified;
			return sqlPartitionKey;
		}
	}

	internal override bool SecurityOnOperationCheck => true;

	/// <summary>Gets the display name that is used to describe the object type in the administration user interface.</summary>
	/// <returns>A string that contains the display name of the object type, which is "Content Database".</returns>
	public override string TypeName => SPResource.GetString("ContentDatabaseTypeName");

	/// <summary>Gets the current number of site collections that are represented in the content database.</summary>
	/// <returns>A 32-bit integer that indicates the current number of top-level sites.</returns>
	public int CurrentSiteCount
	{
		get
		{
			if (!m_IsAttachedToFarm)
			{
				return UnattachedSiteCount();
			}
			if (m_nCurrentSiteCount == -1)
			{
				SPDatabase internalSiteMapProviderDatabase = SPWebService.ContentService.InternalSiteMapProviderDatabase;
				m_nCurrentSiteCount = GetSiteCountFromDb(internalSiteMapProviderDatabase);
			}
			return m_nCurrentSiteCount;
		}
	}

	internal Guid DatabaseId
	{
		get
		{
			if (m_DatabaseId == Guid.Empty)
			{
				try
				{
					string databaseInformation = GetDatabaseInformation("Id");
					if (databaseInformation != null)
					{
						m_DatabaseId = new Guid(databaseInformation);
					}
				}
				catch (FormatException)
				{
				}
			}
			return m_DatabaseId;
		}
		set
		{
			if (value != Guid.Empty)
			{
				SetDatabaseInformation("Id", value.ToString());
			}
			m_DatabaseId = value;
		}
	}

	internal string AlternateAccessMappingXml
	{
		get
		{
			if (m_AlternateAccessMappingXml == null)
			{
				m_AlternateAccessMappingXml = GetDatabaseInformation("AlternateAccessMappingXml");
			}
			return m_AlternateAccessMappingXml;
		}
		set
		{
			SetDatabaseInformation("AlternateAccessMappingXml", value);
			m_AlternateAccessMappingXml = value;
		}
	}

	public uint ConcurrentSiteUpgradeSessionLimit
	{
		get
		{
			if (!m_ConcurrentSiteUpgradeSessionLimit.HasValue)
			{
				try
				{
					string databaseInformation = GetDatabaseInformation("ConcurrentSiteUpgradeSessionLimit");
					m_ConcurrentSiteUpgradeSessionLimit = uint.Parse(databaseInformation, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
				}
			}
			return m_ConcurrentSiteUpgradeSessionLimit.Value;
		}
		set
		{
			SetDatabaseInformation("ConcurrentSiteUpgradeSessionLimit", value.ToString(CultureInfo.InvariantCulture));
			m_ConcurrentSiteUpgradeSessionLimit = value;
		}
	}

	public string LastSweepSyncChangeToken
	{
		get
		{
			return GetDatabaseInformation("_System_LastSweepSyncChangeToken");
		}
		set
		{
			SetDatabaseInformation("_System_LastSweepSyncChangeToken", value);
		}
	}

	public string LastProfileSyncChangeToken
	{
		get
		{
			return GetDatabaseInformation("_System_LastProfileSyncChangeToken");
		}
		set
		{
			SetDatabaseInformation("_System_LastProfileSyncChangeToken", value);
		}
	}

	public string LastMembershipSyncChangeToken
	{
		get
		{
			return GetDatabaseInformation("_System_LastMembershipSyncChangeToken");
		}
		set
		{
			SetDatabaseInformation("_System_LastMembershipSyncChangeToken", value);
		}
	}

	public bool SkipOrphanCheck
	{
		get
		{
			string databaseInformation = GetDatabaseInformation("_SkipOrphanCheck_Until_Time");
			if (!string.IsNullOrEmpty(databaseInformation))
			{
				try
				{
					DateTime dateTime = Convert.ToDateTime(databaseInformation, CultureInfo.InvariantCulture);
					return DateTime.UtcNow <= dateTime;
				}
				catch (FormatException)
				{
				}
			}
			return false;
		}
		set
		{
			string value2 = (value ? DateTime.UtcNow.AddHours(20.0) : DateTime.MinValue).ToString(CultureInfo.InvariantCulture);
			SetDatabaseInformation("_SkipOrphanCheck_Until_Time", value2);
		}
	}

	public override bool IsReadOnly
	{
		get
		{
			if (!base.IsReadOnly)
			{
				return LogicalReadOnly;
			}
			return true;
		}
	}

	internal bool LogicalReadOnly
	{
		get
		{
			return !string.IsNullOrEmpty(GetDatabaseInformation("_LogicalReadOnly"));
		}
		set
		{
			SetDatabaseInformation("_LogicalReadOnly", value ? "1" : null);
		}
	}

	public DateTime LastProfileSyncTime
	{
		get
		{
			if (DateTime.MinValue == profileSyncTime)
			{
				profileSyncTime = GetLastSyncTime("_System_LastProfileSyncTime");
			}
			return profileSyncTime;
		}
		set
		{
			SetLastSyncTime("_System_LastProfileSyncTime", value);
		}
	}

	public DateTime LastLanguageAndRegionSyncTime
	{
		get
		{
			return GetLastSyncTime("_System_LastLanguageAndRegionSyncTime");
		}
		set
		{
			SetLastSyncTime("_System_LastLanguageAndRegionSyncTime", value);
		}
	}

	private string ProcessUserName
	{
		get
		{
			if (currentProcessUserName == null)
			{
				Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
				{
					currentProcessUserName = WindowsIdentity.GetCurrent().Name;
				});
			}
			return currentProcessUserName;
		}
	}

	private string ApplicationPoolUserName
	{
		get
		{
			if (appPoolUserName == null && WebApplication != null && WebApplication.ApplicationPool != null)
			{
				appPoolUserName = WebApplication.ApplicationPool.Username;
			}
			return appPoolUserName;
		}
	}

	internal bool DrainingToAbsTimerJobEnabled
	{
		get
		{
			return false;
		}
		set
		{
			SetBoolValue("_start_draintoabs_TimerJob", value);
		}
	}

	internal bool EnableDirectWriteToAbs
	{
		get
		{
			return false;
		}
		set
		{
			SetBoolValue("_EnableDirectWriteToAbs", value);
		}
	}

	internal bool EnableNonContentDirectWriteToAbs
	{
		get
		{
			return false;
		}
		set
		{
			SetBoolValue("_EnableDirectNonContentWriteToAbs", value);
		}
	}

	public DateTime LastSearchCrawlSyncTime
	{
		get
		{
			DateTime result = DateTime.MinValue;
			string databaseInformation = GetDatabaseInformation("_System_LastCrawlTime");
			if (!string.IsNullOrEmpty(databaseInformation))
			{
				long result2 = 0L;
				if (long.TryParse(databaseInformation, out result2))
				{
					result = new DateTime(result2, DateTimeKind.Utc);
				}
			}
			return result;
		}
		set
		{
			SetDatabaseInformation("_System_LastCrawlTime", value.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture));
		}
	}

	internal int RemoteBlobStoreCollectionId
	{
		get
		{
			int result = 0;
			string databaseInformation = GetDatabaseInformation("RbsCollectionId");
			if (databaseInformation != null)
			{
				try
				{
					result = int.Parse(databaseInformation, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
				}
			}
			return result;
		}
		set
		{
			string value2 = null;
			if (value != 0)
			{
				value2 = value.ToString(CultureInfo.InvariantCulture);
			}
			SetDatabaseInformation("RbsCollectionId", value2);
		}
	}

	internal string RemoteBlobStoreProviderName
	{
		get
		{
			string text = GetDatabaseInformation("RbsProvider");
			if (string.IsNullOrEmpty(text))
			{
				text = null;
			}
			return text;
		}
		set
		{
			string value2 = value;
			if (string.IsNullOrEmpty(value2))
			{
				value2 = null;
			}
			SetDatabaseInformation("RbsProvider", value2);
		}
	}

	internal bool RbsEnabled
	{
		get
		{
			string databaseInformation = GetDatabaseInformation("RbsEnabled");
			return !string.IsNullOrEmpty(databaseInformation);
		}
		set
		{
			SetDatabaseInformation("RbsEnabled", value ? "1" : null);
		}
	}

	internal DateTime LastModifiedTimeForSync
	{
		get
		{
			return m_restoredTimeForReplicaId;
		}
		set
		{
			if (value != DateTime.MinValue)
			{
				m_restoredTimeForReplicaId = value;
			}
		}
	}

	public DateTime RestoredTime
	{
		get
		{
			return m_restoredTime;
		}
		internal set
		{
			m_restoredTime = value;
		}
	}

	public List<SPMaintenanceWindow> MaintenanceWindows
	{
		get
		{
			if (m_maintenanceWindows == null)
			{
				m_maintenanceWindows = new List<SPMaintenanceWindow>();
			}
			return m_maintenanceWindows;
		}
	}

	public SPContentDatabaseExtensionCollection DatabaseExtensions
	{
		get
		{
			if (m_databaseExtensions == null)
			{
				if (IsPostRegisterFixupFlagSet(SPContentDatabasePostRegisterFixupFlag.DatabaseExtensionsPromote))
				{
					ULS.SendTraceTag(4532428u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "null database extensions - this is expected just after the register-spcontentdatabase and before the run of fix-up timer job.");
					if (PromoteProperties())
					{
						if (m_databaseExtensions == null)
						{
							ULS.SendTraceTag(4532429u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "property promotion succeeded but database extensions are still null. Assigning a new collection.");
							m_databaseExtensions = new SPContentDatabaseExtensionCollection();
						}
						else
						{
							ULS.SendTraceTag(4532430u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "property promotion succeeded and got the list of the database extensions.");
						}
						ClearPostRegisterFixupFlag(SPContentDatabasePostRegisterFixupFlag.DatabaseExtensionsPromote);
					}
					else
					{
						ULS.SendTraceTag(4532431u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "property promotion failed, cannot get the list of database extensions, Assigning a new collection.");
						m_databaseExtensions = new SPContentDatabaseExtensionCollection();
					}
				}
				else
				{
					ULS.SendTraceTag(4532432u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "null database extensions, creating a new collection.");
					m_databaseExtensions = new SPContentDatabaseExtensionCollection();
				}
			}
			return m_databaseExtensions;
		}
	}

	internal int PostRegisterFixupFlags
	{
		get
		{
			return m_PostRegisterFixupFlags;
		}
		set
		{
			m_PostRegisterFixupFlags = value;
		}
	}

	private bool InUpgradeSession
	{
		get
		{
			return m_InUpgradeSession;
		}
		set
		{
			m_InUpgradeSession = value;
		}
	}

	/// <summary>Gets or sets the number of sites that can be created before a warning event is generated and the owner of the site collection is notified.</summary>
	/// <returns>A 32-bit integer that specifies the number of sites that can be created before the warning is generated.</returns>
	public int WarningSiteCount
	{
		get
		{
			return m_nWarningSiteCount;
		}
		set
		{
			m_nWarningSiteCount = value;
		}
	}

	/// <summary>Gets or sets the maximum number of sites that can be represented in the content database.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of sites.</returns>
	public int MaximumSiteCount
	{
		get
		{
			return m_nMaximumSiteCount;
		}
		set
		{
			m_nMaximumSiteCount = value;
		}
	}

	/// <summary>Gets the Web application that uses the content database.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application. </returns>
	public SPWebApplication WebApplication
	{
		get
		{
			if (m_WebApplication == null)
			{
				SPDependantWebApplications sPDependantWebApplications = new SPDependantWebApplications(this);
				int num = 0;
				foreach (SPWebApplication item in sPDependantWebApplications)
				{
					num++;
					m_WebApplication = item;
				}
			}
			if (m_WebApplication != null && m_WebApplication.ConfigurationDatabase != null)
			{
				return (SPWebApplication)m_WebApplication.ConfigurationDatabase.GetObject(m_WebApplication.Id);
			}
			if (m_WebApplication == null)
			{
				SPWebService contentService = SPWebService.ContentService;
				if (contentService != null)
				{
					foreach (SPWebApplication webApplication in contentService.WebApplications)
					{
						if (webApplication.ContentDatabases[base.Id] != null)
						{
							ULS.SendTraceTag(5863194u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Database {0} with Id {1} has no dependency on any web application but in the ContentDatabases collection of web application {2}.", base.Name, base.Id, webApplication.Name);
							m_WebApplication = webApplication;
							break;
						}
					}
				}
			}
			return m_WebApplication;
		}
		internal set
		{
			m_WebApplication = value;
		}
	}

	/// <summary>Gets the change token used to log the next change in the change log for the content database.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPChangeToken" /> object that represents the current change token.</returns>
	public SPChangeToken CurrentChangeToken => new SPChangeToken(this);

	/// <summary>Gets the collection of site collections that are represented in the content database. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPSiteCollection" /> object that represents the collection of site collections. </returns>
	public SPSiteCollection Sites => GetSites(SPUrlZone.Default);

	internal bool IsSiteRestoreCapable
	{
		get
		{
			Version schemaVersion = SchemaVersion;
			Version version = new Version("4.1.1.0");
			if (schemaVersion >= version)
			{
				return true;
			}
			return false;
		}
	}

	internal Version SchemaVersion
	{
		get
		{
			Version buildVersion = base.BuildVersion;
			return base.VersionsCache[new Guid("6333368D-85F0-4EF5-8241-5252B12B2E50")];
		}
	}

	internal Version Phase2SequenceSchemaVersion
	{
		get
		{
			Version buildVersion = base.BuildVersion;
			return base.VersionsCache[new Guid("1A707EF5-45B2-4235-9327-021E5F9B8BB0")];
		}
	}

	internal SPSqlSchema Schema => SPSqlSchema.GetSchemaForVersion(SchemaVersion);

	internal Version StoredProceduresSchemaVersion
	{
		get
		{
			Version buildVersion = base.BuildVersion;
			return base.VersionsCache[new Guid("980ACB89-1B99-4E1F-A039-187CAD928276")];
		}
	}

	internal bool SupportsNextBSNAllocated
	{
		get
		{
			if (SchemaVersion >= new Version("16.0.63.0"))
			{
				return StoredProceduresSchemaVersion >= new Version("16.0.52.0");
			}
			return false;
		}
	}

	internal bool SupportsDocVersionEvents
	{
		get
		{
			if (SchemaVersion >= new Version("16.0.50.0"))
			{
				return StoredProceduresSchemaVersion >= new Version("16.0.33.0");
			}
			return false;
		}
	}

	internal bool SupportsDocVersionEventsImportExport => StoredProceduresSchemaVersion >= new Version("16.0.41.0");

	internal bool SupportsDynamicClaims
	{
		get
		{
			bool flag = SchemaVersion >= new Version("16.0.45.0");
			bool result = StoredProceduresSchemaVersion >= new Version("16.0.30.0");
			if (flag)
			{
				return result;
			}
			return false;
		}
	}

	internal bool SupportsNewETagComputation => SchemaVersion >= new Version("16.0.37.0");

	internal bool SupportsDeferSiteDeleteEvent => StoredProceduresSchemaVersion >= new Version("16.0.76.0");

	internal bool SupportsPrefixSuffixForUniqueFileName => StoredProceduresSchemaVersion >= new Version("16.0.55.0");

	internal bool Supports_proc_DeleteAllSitesButV2 => StoredProceduresSchemaVersion >= new Version("16.0.34.0");

	internal bool Supports_proc_GradualDeleteSites => StoredProceduresSchemaVersion >= new Version("16.0.32.0");

	internal bool SupportsItemLevelChangeLogQuery => StoredProceduresSchemaVersion >= new Version("16.0.81.0");

	internal bool Supports_proc_DelayedSiteDeletion => StoredProceduresSchemaVersion >= new Version("16.0.74.0");

	internal bool SupportsExtraETagChecks => StoredProceduresSchemaVersion >= new Version("16.0.17.0");

	internal bool SupportsRestoreSiteAsDeleted => StoredProceduresSchemaVersion >= new Version("16.0.24.0");

	internal bool SupportsReturnActualChangeTokenForChanges => StoredProceduresSchemaVersion >= new Version("16.0.28.0");

	internal bool SupportsDocProcessTimerJobStorProcs => StoredProceduresSchemaVersion >= new Version("16.0.8.0");

	internal bool SupportsDocProcessTimerJobTVFs => SchemaVersion >= new Version("16.0.21.0");

	internal bool SupportsGetRunnableWorkItemsForUser => StoredProceduresSchemaVersion >= new Version("16.0.26.0");

	internal bool SupportsGetWorkItemsWithPayload => StoredProceduresSchemaVersion >= new Version("16.0.72.0");

	internal bool SupportsSiteIdInWorkItemsSProc => StoredProceduresSchemaVersion >= new Version("16.0.46.0");

	internal bool SupportsMUIDataInSPWebInfo
	{
		get
		{
			bool flag = SchemaVersion >= new Version("16.0.62.0");
			bool result = StoredProceduresSchemaVersion >= new Version("16.0.51.0");
			if (flag)
			{
				return result;
			}
			return false;
		}
	}

	internal bool SupportsPagedCopySite => StoredProceduresSchemaVersion >= new Version("16.0.58.0");

	internal SPSiteMasterManager SiteMasterManager
	{
		get
		{
			if (m_SiteMasterManager == null)
			{
				m_SiteMasterManager = new SPSiteMasterManager(this);
			}
			return m_SiteMasterManager;
		}
	}

	internal bool SupportsAppRecycleBin => StoredProceduresSchemaVersion >= new Version(16, 0, 6, 0);

	internal bool SupportsRuntimeFeatureUpgrade => StoredProceduresSchemaVersion >= new Version("16.0.9.0");

	internal bool SupportsABSForDocStreams => StoredProceduresSchemaVersion >= new Version("16.0.13.0");

	internal bool SupportsBITSStubFileCleanUp => StoredProceduresSchemaVersion >= new Version("16.0.31.0");

	internal bool SupportsPermMaskGroupId => StoredProceduresSchemaVersion >= new Version("16.0.15.0");

	internal bool SupportsSubSettingsCache => SchemaVersion >= new Version("16.0.38.0");

	internal bool SupportsAllListsFlags2 => SchemaVersion >= new Version("16.0.48.0");

	internal bool SupportsSiteUpgradeRetry => StoredProceduresSchemaVersion >= new Version("16.0.13.0");

	internal bool SupportsSQLFeatureUpgrade => StoredProceduresSchemaVersion >= new Version("16.0.12.0");

	internal bool SupportsUserIdInSiteUpgradeSessions => StoredProceduresSchemaVersion >= new Version("16.0.14.0");

	internal bool SupportsHostHeaderConversion => StoredProceduresSchemaVersion >= new Version("16.0.16.0");

	internal bool SupportsReadDeleteIsForMigration => StoredProceduresSchemaVersion >= new Version("16.0.20.0");

	internal bool SupportsGetTablesWithNonEmptyPartitionIdRows
	{
		get
		{
			bool flag = SchemaVersion >= new Version("16.0.42.0");
			bool result = StoredProceduresSchemaVersion >= new Version("16.0.27.0");
			if (flag)
			{
				return result;
			}
			return false;
		}
	}

	internal bool SupportsVerificationForABSDraining => StoredProceduresSchemaVersion >= new Version("16.0.22.0");

	internal bool SupportsWholeDBForABSDraining => StoredProceduresSchemaVersion >= new Version("16.0.29.0");

	internal bool SupportsAclPropagation => StoredProceduresSchemaVersion >= new Version("16.0.45.0");

	internal bool SupportsGetOwnerForSites => StoredProceduresSchemaVersion >= new Version("16.0.36.0");

	internal bool SupportsAuditSettings => StoredProceduresSchemaVersion >= new Version("16.0.40.0");

	internal bool SupportsSiteMasterInvalidationTimerJob => StoredProceduresSchemaVersion >= new Version("16.0.53.0");

	internal bool SupportsDirectWriteToAzure => StoredProceduresSchemaVersion >= new Version("16.0.54.0");

	internal bool SupportsFastReadRootWebProperties => StoredProceduresSchemaVersion >= new Version("16.0.61.0");

	internal bool SupportsNonContentDirectWriteToAzure => SchemaVersion >= new Version("16.0.65.0");

	internal bool SupportsRootWebTemplateId => StoredProceduresSchemaVersion >= new Version("16.0.63.0");

	internal bool SupportsGetOldWorkItemAndCountInTypes => StoredProceduresSchemaVersion >= new Version("16.0.64.0");

	internal bool SupportsAllSitesFlags2 => StoredProceduresSchemaVersion >= new Version("16.0.65.0");

	internal bool SupportsAadPassThroughPolicyId => StoredProceduresSchemaVersion >= new Version("16.0.70.0");

	internal bool SupportsUpdateAllSitesDateRowAdded => StoredProceduresSchemaVersion >= new Version("16.0.68.0");

	internal bool SupportsDeferredAclUpdates => StoredProceduresSchemaVersion >= new Version("16.0.69.0");

	internal bool SupportsOriginatorId
	{
		get
		{
			if (SchemaVersion >= new Version("16.0.77.0"))
			{
				return StoredProceduresSchemaVersion >= new Version("16.0.85.0");
			}
			return false;
		}
	}

	internal bool SupportsStorageAutomaticMode => StoredProceduresSchemaVersion >= new Version("16.0.73.0");

	internal bool SupportsSetQuotaWarningOnAuto => StoredProceduresSchemaVersion >= new Version("16.0.77.0");

	internal bool SupportsProcessStorageMetricsChangesV2 => StoredProceduresSchemaVersion >= new Version("16.0.80.0");

	internal bool SupportsCleanupExpiredStreamsLastExpireTime => StoredProceduresSchemaVersion >= new Version("16.0.82.0");

	internal bool SupportsGetSecondaryOwnerForSites => StoredProceduresSchemaVersion >= new Version("16.0.86.0");

	internal bool SupportsAlertImportExport => StoredProceduresSchemaVersion >= new Version("16.0.88.0");

	internal bool SupportsRecycleBin3Functions => StoredProceduresSchemaVersion >= new Version("16.0.90.0");

	internal bool SupportsNewStorageMetricsColumns
	{
		get
		{
			if (SchemaVersion >= new Version("16.0.79.0"))
			{
				return StoredProceduresSchemaVersion >= new Version("16.0.91.0");
			}
			return false;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the content database is paired to a Windows SharePoint Services 2.0 content database.</summary>
	/// <returns>true if the content database is paired to a Windows SharePoint Services 2.0 content database; otherwise, false.</returns>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	public virtual bool IsPaired { get; set; }

	/// <summary>Returns a value that indicates whether the content database can be migrated. </summary>
	/// <returns>true if the content database can be migrated; otherwise, false.</returns>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	public virtual bool CanMigrate => false;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPRemoteBlobStorageSettings" />.</returns>
	public SPRemoteBlobStorageSettings RemoteBlobStorageSettings
	{
		get
		{
			if (m_rbsSettings == null)
			{
				m_rbsSettings = new SPRemoteBlobStorageSettings();
			}
			m_rbsSettings.SetContentDatabase(this);
			return m_rbsSettings;
		}
	}

	public SPSiteSubscriptionCollection SiteSubscriptions => new SPSiteSubscriptionCollection(this);

	public SPFollowableListCollection FollowableLists => new SPFollowableListCollection(this);

	public SPCorruptionChecker CorruptionChecker => new SPCorruptionChecker(this);

	internal int GetSiteCountFromDb(SPDatabase db)
	{
		using SPSqlCommand sPSqlCommand = ((db is SPSiteMapDatabase) ? SPStoredProceduresSiteMap.proc_getSiteCount(base.Id) : SPStoredProceduresConfig.proc_getSiteCount(base.Id));
		using SqlDataReader sqlDataReader = db.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
		if (sqlDataReader.Read())
		{
			return sqlDataReader.GetInt32(0);
		}
		return 0;
	}

	private void SetLastSyncTime(string key, DateTime value)
	{
		string value2 = value.ToString(CultureInfo.InvariantCulture);
		SetDatabaseInformation(key, value2);
	}

	private DateTime GetLastSyncTime(string key)
	{
		string databaseInformation = GetDatabaseInformation(key);
		if (!string.IsNullOrEmpty(databaseInformation))
		{
			try
			{
				return Convert.ToDateTime(databaseInformation, CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
			}
		}
		return DateTime.MinValue;
	}

	private void SetBoolValue(string key, bool value)
	{
		string value2 = value.ToString(CultureInfo.InvariantCulture);
		SetDatabaseInformation(key, value2);
	}

	private bool GetBoolValue(string key)
	{
		string databaseInformation = GetDatabaseInformation(key);
		if (!string.IsNullOrEmpty(databaseInformation))
		{
			try
			{
				return Convert.ToBoolean(databaseInformation, CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
			}
		}
		return false;
	}

	public List<Guid> GetSitesInUserSyncQueue(int maxRetryCount)
	{
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSitesInUserSyncQueue(maxRetryCount);
		using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand);
		while (sqlDataReader.Read())
		{
			Guid item = (Guid)sqlDataReader["SiteID"];
			list.Add(item);
		}
		return list;
	}

	public void AddSitesToUserSyncQueue(bool forceSync, List<Guid> siteIds)
	{
		if (siteIds == null)
		{
			throw new ArgumentNullException("siteIds");
		}
		if (siteIds.Count == 0)
		{
			return;
		}
		SPStoredProceduresContent.tvpArrayOfGuids Sites;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_AddSitesToUserSyncQueue(forceSync, out Sites);
		foreach (Guid siteId in siteIds)
		{
			Sites.Add(siteId);
		}
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	public void WriteFailedSiteInUserSyncQueue(Guid siteId, int maxRetryCount, string errorMessage)
	{
		Guid? siteId2 = siteId;
		int? maxRetryCount2 = maxRetryCount;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_WriteFailedSiteInUserSyncQueue(siteId2, errorMessage, maxRetryCount2);
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	public void RemoveSiteFromUserSyncQueue(Guid siteId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RemoveSiteFromUserSyncQueue(siteId);
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	internal IEnumerable<SqlSchema> GetSchemasIncludingExtensions()
	{
		List<SqlSchema> list = new List<SqlSchema>();
		list.Add(Schema);
		foreach (SPContentDatabaseExtension item in (IEnumerable<SPContentDatabaseExtension>)DatabaseExtensions)
		{
			foreach (SqlSchema item2 in item.SchemasForVersion)
			{
				list.Add(item2);
			}
		}
		return list;
	}

	public SPMaintenanceWindow GetMaintenanceWindow(DateTime date)
	{
		if (m_maintenanceWindows != null)
		{
			foreach (SPMaintenanceWindow maintenanceWindow in m_maintenanceWindows)
			{
				if (maintenanceWindow != null && maintenanceWindow.ShouldNotify(date))
				{
					return maintenanceWindow;
				}
			}
		}
		return null;
	}

	private int UnattachedSiteCount()
	{
		int result = m_nCurrentSiteCount;
		if (m_nCurrentSiteCount == -1)
		{
			using SqlCommand sqlCommand = new SqlCommand("SELECT count(*) FROM Sites");
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
			if (sqlDataReader.Read())
			{
				result = sqlDataReader.GetInt32(0);
			}
		}
		return result;
	}

	public SPDeletedSite GetDeletedSite(Guid id)
	{
		return new SPDeletedSite(this, id);
	}

	internal SPSiteCollection GetSites(SPUrlZone urlZone)
	{
		return new SPSiteCollection(this, urlZone);
	}

	/// <summary>Reserved for internal use.</summary>
	public SPContentDatabase()
	{
		((ISupportSnapshotUpgrade)this).SupportsSnapshotUpgrade = true;
	}

	/// <summary>Creates the content database.</summary>
	public override void Provision()
	{
		bool fromScratch = (AddFlags & 0x80) != 0;
		BaseProvision(fromScratch);
	}

	internal void BaseProvision(bool fromScratch)
	{
		if (!fromScratch && base.Exists)
		{
			ULS.SendTraceTag(3408157u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Database already exists. Not restoring over it.");
			fromScratch = true;
		}
		if (!fromScratch)
		{
			Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(1);
			dictionary.Add(DatabaseOptions.AutoClose, value: false);
			SPDatabase.Provision(this, base.ConnectionString, SqlFile.ContentDatabasePreBake, dictionary);
			Invalidate();
		}
		else
		{
			Dictionary<DatabaseOptions, bool> dictionary2 = new Dictionary<DatabaseOptions, bool>(1);
			dictionary2.Add(DatabaseOptions.AutoClose, value: false);
			SPDatabase.Provision(this, base.ConnectionString, SqlFile.ContentDatabase, dictionary2);
		}
		SqlConnection.ClearAllPools();
		IEnumerable<Type> registeredDatabaseExtensionTypes = SPWebService.ContentService.RegisteredDatabaseExtensionTypes;
		SPContentDatabaseExtensionCollection databaseExtensions = DatabaseExtensions;
		ULS.SendTraceTag(5841603u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Fetched extensions from content service.");
		foreach (Type item in registeredDatabaseExtensionTypes)
		{
			ULS.SendTraceTag(5841604u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Adding extension {0} to database.", item.Name);
			SPContentDatabaseExtension extension = (SPContentDatabaseExtension)Activator.CreateInstance(item);
			databaseExtensions.Add(extension);
		}
		ULS.SendTraceTag(5841605u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Database has {0} extensions.", DatabaseExtensions.Count());
		ULS.SendTraceTag(3731481u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Provisioning extensions with fromScratch = {0}.", fromScratch);
		if (fromScratch)
		{
			databaseExtensions.ProvisionAllLatestSchemas(this);
		}
		else
		{
			databaseExtensions.ProvisionAllPrebakedCompatibleSchemas(this);
		}
		Guid databaseId = DatabaseId;
		if (databaseId != Guid.Empty)
		{
			base.Id = DatabaseId;
		}
	}

	/// <summary>Returns the first 1000 changes listed in the change log for the content database.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the first 1000 changes listed in the change log.</returns>
	public SPChangeCollection GetChanges()
	{
		return GetChanges(new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true));
	}

	public SortedList<Guid, SortedList<int, byte[]>> GetSitesFromSids(List<byte[]> UserSids, bool includeInactiveUsers)
	{
		SortedList<Guid, SortedList<int, byte[]>> sortedList = new SortedList<Guid, SortedList<int, byte[]>>();
		SPStoredProceduresContent.tvpArrayOfBinary sidTable;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSitesFromSIDs(out sidTable, includeInactiveUsers);
		foreach (byte[] UserSid in UserSids)
		{
			sidTable.Add(UserSid);
		}
		using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand);
		while (sqlDataReader.Read())
		{
			Guid key = (Guid)sqlDataReader["tp_SiteID"];
			byte[] value = (byte[])sqlDataReader["tp_SystemID"];
			int key2 = (int)sqlDataReader["tp_ID"];
			if (!sortedList.ContainsKey(key))
			{
				sortedList.Add(key, new SortedList<int, byte[]>());
			}
			sortedList[key].Add(key2, value);
		}
		return sortedList;
	}

	/// <summary>Returns the collection of content database changes, starting from a specified date. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time. If the token refers to a time before the start of the current change log, an <see cref="T:Microsoft.SharePoint.SPException" /> exception is thrown. </param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes that have been logged over a specified period of time.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the start change token.</param>
	/// <param name="changeTokenEnd">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the end change token.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd)
	{
		return GetChanges(changeToken, changeTokenEnd, ignoreStartNotFoundError: false, 1000L, includeInternalSecurityPolicyChanges: false);
	}

	internal SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd, bool ignoreStartNotFoundError, long fetchLimit, bool includeInternalSecurityPolicyChanges)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		sPChangeQuery.ChangeTokenEnd = changeTokenEnd;
		sPChangeQuery.IgnoreStartTokenNotFoundError = ignoreStartNotFoundError;
		sPChangeQuery.FetchLimit = fetchLimit;
		sPChangeQuery.IncludeInternalSecurityPolicyChanges = includeInternalSecurityPolicyChanges;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes from the change log that have been filtered by the specified query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes. The maximum number of changes that can be returned in a single collection is 1000.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPChangeQuery" /> object that represents the query to perform against the change log.</param>
	public SPChangeCollection GetChanges(SPChangeQuery query)
	{
		return new SPChangeCollection(this, query);
	}

	public bool IsSiteScheduledForDeletion(Guid siteId)
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_IsSiteScheduledForDeletion(siteId))
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue > 0)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Repairs the content database.</summary>
	/// <returns>An XML string that specifies the type, name, and ID of site collections, Web sites, lists, or documents that are orphaned when the content database is repaired.</returns>
	/// <param name="DeleteCorruption">true to release the resources of orphaned site collections, Web sites, lists, and documents during the repair; otherwise, false.</param>
	public string Repair(bool DeleteCorruption)
	{
		uint orphanCount;
		return RepairCore(DeleteCorruption, collectResults: true, out orphanCount);
	}

	internal string RepairCore(bool DeleteCorruption, bool collectResults, out uint orphanCount)
	{
		StringBuilder stringBuilder = new StringBuilder();
		uint pcSites = 0u;
		uint pcWebs = 0u;
		object pvarSubwebs = null;
		uint pcSubwebs = 0u;
		object pvarRootDocs = null;
		uint pcRootDocs = 0u;
		object pvarLists = null;
		uint pcLists = 0u;
		object pvarResults = null;
		bool[] array = null;
		List<SPMissingSecurityScope> list = null;
		object pvarSites;
		object pvarWebs;
		if (!DeleteCorruption)
		{
			SPFarm.Request.DetectOrphans(base.Id, out pvarSites, out pcSites, out pvarWebs, out pcWebs, out pvarSubwebs, out pcSubwebs, out pvarRootDocs, out pcRootDocs, out pvarLists, out pcLists);
		}
		else
		{
			SPFarm.Request.RepairOrphans(base.Id, out pvarSites, out pcSites, out pvarWebs, out pcWebs, out pvarSubwebs, out pcSubwebs, out pvarRootDocs, out pcRootDocs, out pvarLists, out pcLists, out pvarResults);
			if (pvarResults != null)
			{
				array = (bool[])pvarResults;
			}
		}
		list = CorruptionChecker.CheckForMissingSecurityScopesCore(DeleteCorruption);
		orphanCount = pcSites + pcWebs + pcSubwebs + pcRootDocs + pcLists + (uint)list.Count;
		if (!collectResults)
		{
			return string.Empty;
		}
		XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
		xmlTextWriter.WriteStartElement("OrphanedObjects");
		xmlTextWriter.WriteAttributeString("Count", orphanCount.ToString(CultureInfo.InvariantCulture));
		xmlTextWriter.Formatting = Formatting.Indented;
		SPConfigurationDatabase configurationDatabase = SPFarm.Local.ConfigurationDatabase;
		object[,] array2 = (object[,])pvarSites;
		for (uint num = 0u; num < pcSites; num++)
		{
			Guid siteId = new Guid((byte[])array2[0u, num]);
			xmlTextWriter.WriteStartElement("Orphan");
			xmlTextWriter.WriteAttributeString("Type", "SPSite");
			xmlTextWriter.WriteAttributeString("Id", siteId.ToString("B").ToUpper(CultureInfo.InvariantCulture));
			if (pvarResults != null)
			{
				xmlTextWriter.WriteAttributeString("Deleted", array[num] ? "Yes" : "No");
				if (array[num])
				{
					configurationDatabase.RemoveSite(siteId, base.Id);
				}
			}
			xmlTextWriter.WriteEndElement();
		}
		array2 = (object[,])pvarWebs;
		for (uint num = 0u; num < pcWebs; num++)
		{
			xmlTextWriter.WriteStartElement("Orphan");
			xmlTextWriter.WriteAttributeString("Type", "SPWeb");
			xmlTextWriter.WriteAttributeString("Name", (string)array2[1u, num]);
			xmlTextWriter.WriteAttributeString("Id", new Guid((byte[])array2[0u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
			if (pvarResults != null)
			{
				xmlTextWriter.WriteAttributeString("Deleted", array[num + pcSites] ? "Yes" : "No");
			}
			xmlTextWriter.WriteEndElement();
		}
		array2 = (object[,])pvarSubwebs;
		for (uint num = 0u; num < pcSubwebs; num++)
		{
			xmlTextWriter.WriteStartElement("Orphan");
			xmlTextWriter.WriteAttributeString("Type", "SPWeb");
			xmlTextWriter.WriteAttributeString("Name", (string)array2[1u, num]);
			xmlTextWriter.WriteAttributeString("Id", new Guid((byte[])array2[0u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
			if (pvarResults != null)
			{
				xmlTextWriter.WriteAttributeString("Deleted", array[num + pcSites + pcWebs] ? "Yes" : "No");
			}
			xmlTextWriter.WriteEndElement();
		}
		if (pvarRootDocs != null)
		{
			array2 = (object[,])pvarRootDocs;
			for (uint num = 0u; num < pcRootDocs; num++)
			{
				xmlTextWriter.WriteStartElement("Orphan");
				xmlTextWriter.WriteAttributeString("Type", "SPWeb");
				xmlTextWriter.WriteAttributeString("Id", new Guid((byte[])array2[0u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
				xmlTextWriter.WriteAttributeString("SiteId", new Guid((byte[])array2[1u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
				if (pvarResults != null)
				{
					xmlTextWriter.WriteAttributeString("Deleted", array[num + pcSites + pcWebs + pcSubwebs] ? "Yes" : "No");
				}
				xmlTextWriter.WriteEndElement();
			}
		}
		array2 = (object[,])pvarLists;
		for (uint num = 0u; num < pcLists; num++)
		{
			xmlTextWriter.WriteStartElement("Orphan");
			xmlTextWriter.WriteAttributeString("Type", "SPList");
			if (array2[1u, num] != null)
			{
				xmlTextWriter.WriteAttributeString("Name", (string)array2[1u, num]);
			}
			xmlTextWriter.WriteAttributeString("Id", new Guid((byte[])array2[0u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
			if (array2[3u, num] != null)
			{
				xmlTextWriter.WriteAttributeString("SiteId", new Guid((byte[])array2[3u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
			}
			if (array2[2u, num] != null)
			{
				xmlTextWriter.WriteAttributeString("WebId", new Guid((byte[])array2[2u, num]).ToString("B").ToUpper(CultureInfo.InvariantCulture));
			}
			if (pvarResults != null)
			{
				xmlTextWriter.WriteAttributeString("Deleted", array[num + pcSites + pcWebs + pcSubwebs + pcRootDocs] ? "Yes" : "No");
			}
			xmlTextWriter.WriteEndElement();
		}
		foreach (SPMissingSecurityScope item in list)
		{
			xmlTextWriter.WriteStartElement("Orphan");
			xmlTextWriter.WriteAttributeString("Type", "SecurityScope");
			xmlTextWriter.WriteAttributeString("SiteId", item.SiteId.ToString("B").ToUpper(CultureInfo.InvariantCulture));
			xmlTextWriter.WriteAttributeString("Name", item.ScopeUrl);
			xmlTextWriter.WriteAttributeString("InRecycleBin", item.InRecycleBin ? "Yes" : "No");
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.Close();
		return stringBuilder.ToString();
	}

	public string RepairSiteOrphans(bool repair, bool force, bool noRetention = false)
	{
		SPContentDatabaseIntegrity sPContentDatabaseIntegrity = new SPContentDatabaseIntegrity(WebApplication, this, standalone: true, SPManager.Instance.Log);
		sPContentDatabaseIntegrity.CheckSiteOrphans();
		if (repair)
		{
			sPContentDatabaseIntegrity.RepairSiteOrphans(force, noRetention);
		}
		if (sPContentDatabaseIntegrity.TestResults.Count > 0)
		{
			return sPContentDatabaseIntegrity.GetResult();
		}
		return string.Empty;
	}

	/// <summary>Migrates settings between paired content databases.</summary>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	public virtual void Migrate()
	{
	}

	/// <summary>Migrates settings from a paired content database with the option of including all children.</summary>
	/// <param name="includeChildren">true if children are included; otherwise, false. The default value is false.</param>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	public virtual void Migrate(bool includeChildren)
	{
	}

	/// <summary>Upgrades the content database from a previous release to the current release, with the option of upgrading all its children in the upgrade hierarchy. </summary>
	/// <param name="recursively">true to include children in the upgrade; otherwise, false. The default value is false.</param>
	public override void Upgrade(bool recursively)
	{
		SPWebApplication sPWebApplication = (SPWebApplication)UpgradeContext[typeof(SPWebApplication)];
		try
		{
			SPDatabase.GetSqlVersion(base.SqlSession, out var _, out var _, out var _, out var _);
		}
		catch (SqlException)
		{
			base.UpgradeManager.Log.ErrorTag(2461980u, string.Format(CultureInfo.InvariantCulture, "Database [{0}] isn't responding. Skip upgrading", new object[1] { this }));
			return;
		}
		if (sPWebApplication == null)
		{
			sPWebApplication = WebApplication;
		}
		if (sPWebApplication == null)
		{
			throw new SPUpgradeException(string.Format(CultureInfo.InvariantCulture, "Fail to find the parent SPWebApplication when upgrading Content Database {0}", new object[1] { this }));
		}
		bool flag = SPFarm.Local.CurrentUserIsAdministrator();
		try
		{
			RunWithConcurrencyRetries(delegate
			{
				InUpgradeSession = true;
				Update();
			});
			if (flag)
			{
				SPSecurity.RunAsUser(SPUserToken.SystemAccount, delegate
				{
					base.Upgrade(recursively);
				});
			}
			else
			{
				base.Upgrade(recursively);
			}
		}
		finally
		{
			RunWithConcurrencyRetries(delegate
			{
				InUpgradeSession = false;
				Update();
			});
			Invalidate();
			base.UpgradeManager.UpgradeContext[typeof(SPWebApplication)] = null;
		}
	}

	public void Move(SPContentDatabase destinationDb, List<SPSite> sitesToMove, out Dictionary<SPSite, string> failedSites)
	{
		Move(destinationDb, sitesToMove, null, out failedSites);
	}

	public void Move(SPContentDatabase destinationDb, List<SPSite> sitesToMove, Dictionary<string, string> rbsProviderMap, out Dictionary<SPSite, string> failedSites)
	{
		Dictionary<SPDeletedSite, string> failedDeletedSites = null;
		Move(destinationDb, sitesToMove, null, rbsProviderMap, out failedSites, out failedDeletedSites);
	}

	internal void Move(SPContentDatabase destinationDb, List<SPSite> sitesToMove, List<SPDeletedSite> deletedSitesToMove, Dictionary<string, string> rbsProviderMap, out Dictionary<SPSite, string> failedSites, out Dictionary<SPDeletedSite, string> failedDeletedSites, bool copyEvents = false)
	{
		using (new SPMonitoredScope("SPContentDatabase Move SPSites", TraceSeverity.Medium))
		{
			Dictionary<int, int> dictionary = null;
			if (destinationDb == null)
			{
				throw new ArgumentNullException("destinationDb");
			}
			if (WebApplication == null || destinationDb.WebApplication == null || WebApplication.Id != destinationDb.WebApplication.Id)
			{
				throw new SPException(SPResource.GetString("DBMergeDifferentWebApplication"));
			}
			if (destinationDb.MaximumSiteCount == destinationDb.CurrentSiteCount)
			{
				throw new SPException(SPResource.GetString("ContentDatabaseMaxQuota", destinationDb.Name));
			}
			if (rbsProviderMap != null)
			{
				SPRemoteBlobStorageSettings remoteBlobStorageSettings = RemoteBlobStorageSettings;
				SPRemoteBlobStorageSettings remoteBlobStorageSettings2 = destinationDb.RemoteBlobStorageSettings;
				if (!remoteBlobStorageSettings.Enabled)
				{
					ULS.SendTraceTag(1832347761u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Shallow site move: Source database is not RBS-enabled.");
					throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("rbsProviderMap");
				}
				if (!remoteBlobStorageSettings2.Enabled)
				{
					ULS.SendTraceTag(1832347762u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Shallow site move: Target database is not RBS-enabled.");
					throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("rbsProviderMap");
				}
				SqlRemoteBlobSession sqlRemoteBlobSession = new SqlRemoteBlobSession(base.SqlSession);
				Dictionary<string, int> dictionary2 = sqlRemoteBlobSession.ListProvidersWithIds();
				SqlRemoteBlobSession sqlRemoteBlobSession2 = new SqlRemoteBlobSession(destinationDb.SqlSession);
				Dictionary<string, int> dictionary3 = sqlRemoteBlobSession2.ListProvidersWithIds();
				dictionary = new Dictionary<int, int>(rbsProviderMap.Count);
				foreach (KeyValuePair<string, string> item in rbsProviderMap)
				{
					if (!dictionary2.TryGetValue(item.Key, out var value))
					{
						ULS.SendTraceTag(1832347763u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Shallow site move: Provider {0} not registered in source database {1}.", item.Key, base.Name);
						throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("rbsProviderMap");
					}
					if (!dictionary3.TryGetValue(item.Value, out var value2))
					{
						ULS.SendTraceTag(1832347764u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Shallow site move: Provider {0} not registered in target database {1}.", item.Value, destinationDb.Name);
						throw Microsoft.SharePoint.Utilities.SPUtility.GetStandardArgumentException("rbsProviderMap");
					}
					dictionary.Add(value, value2);
				}
			}
			SPSiteCollectionCopier sPSiteCollectionCopier = new SPSiteCollectionCopier(this, destinationDb, sitesToMove, deletedSitesToMove);
			sPSiteCollectionCopier.MoveInternal(SiteLockModifier.NoChange, dictionary, out failedSites, out failedDeletedSites, copyEvents);
		}
	}

	public bool DoesSiteMasterExist(string templateName, uint language, int compatibilityLevel)
	{
		return SiteMasterManager.DoesSiteMasterExist(templateName, language, compatibilityLevel);
	}

	public void EnsureSiteMasterExists(string templateName, uint language, int compatibilityLevel)
	{
		SiteMasterManager.EnsureSiteMaster(templateName, language, compatibilityLevel);
	}

	/// <summary>Gets the collection of work items that are associated with the content database based on the specified work item type.</summary>
	/// <param name="workItemType">A System.Guid object that specifies the type of work items in the collection.</param>
	public SPWorkItemCollection GetActiveWorkItems(Guid workItemType)
	{
		return new SPWorkItemCollection(this, workItemType);
	}

	/// <summary>Returns the individual work items, number of columns, and number of rows in the specified work item collection as output parameters.</summary>
	/// <param name="workItems">An <see cref="T:Microsoft.SharePoint.SPWorkItemCollection" /> object that represents the work items.</param>
	/// <param name="dwColCount">A 32-bit unsigned integer that specifies the number of work item columns.</param>
	/// <param name="dwRowCount">A 32-bit unsigned integer that specifies the number of work item rows.</param>
	/// <param name="varWorkItems">An object that represents the individual work items.</param>
	public void GetWorkItems(SPWorkItemCollection workItems, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		GetWorkItems(workItems, null, null, out dwColCount, out dwRowCount, out varWorkItems);
	}

	private void GetWorkItems(SPWorkItemCollection workItems, Guid? siteId, int? userId, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		GetWorkItems(workItems, siteId, userId, null, null, out dwColCount, out dwRowCount, out varWorkItems);
	}

	private void GetWorkItems(SPWorkItemCollection workItems, Guid? siteId, int? userId, Guid? subType, string textPayload, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		if (userId.HasValue && !siteId.HasValue)
		{
			throw new ArgumentException(null, "siteId");
		}
		dwColCount = 0u;
		dwRowCount = 0u;
		varWorkItems = null;
		try
		{
			uint num = 0u;
			int num2 = 15;
			object[,] array = null;
			Guid workItemType = workItems.WorkItemType;
			Guid? processingId = workItems.ProcessingId;
			Guid? siteId2 = siteId;
			Guid? workItemType2 = workItemType;
			int? maxFetchSize = workItems.ProcessingBatchSize;
			int? throttleThreshold = workItems.ProcessingThrottle;
			int? userId2 = userId;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetRunnableWorkItems(processingId, siteId2, workItemType2, null, maxFetchSize, throttleThreshold, userId2, subType, textPayload ?? null);
			if (!SupportsGetRunnableWorkItemsForUser && userId.HasValue)
			{
				sPSqlCommand.Parameters.RemoveAt("@UserId");
			}
			sPSqlCommand.CommandTimeout = 300;
			SqlSession sqlSession = base.SqlSession;
			if (sqlSession.MinimumCommandTimeout == 0 || sqlSession.MinimumCommandTimeout > sPSqlCommand.CommandTimeout)
			{
				sqlSession = new SqlSession(sqlSession);
				sqlSession.MinimumCommandTimeout = sPSqlCommand.CommandTimeout;
			}
			using (SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				int num3 = 0;
				ArrayList arrayList = new ArrayList();
				num = 0u;
				while (sqlDataReader.Read())
				{
					object[] array2 = new object[num2];
					sqlDataReader.GetValues(array2);
					arrayList.Add(array2);
					num++;
				}
				array = new object[num2, num];
				IEnumerator enumerator = arrayList.GetEnumerator();
				while (enumerator.MoveNext())
				{
					object[] array3 = (object[])enumerator.Current;
					for (int i = 0; i < num2; i++)
					{
						array[i, num3] = array3[i];
					}
					num3++;
				}
			}
			varWorkItems = array;
			dwColCount = (uint)num2;
			dwRowCount = num;
			if (dwRowCount != 0)
			{
				try
				{
					ULS.SendTraceTag(959657571u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "WorkItems: Type {0}: Dequeued {1} work items by database work item host", workItemType.ToString(), dwRowCount);
					return;
				}
				catch
				{
					return;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(943208564u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "{0}", ex.ToString());
			throw;
		}
	}

	void ISPWorkItemHost.GetWorkItemsForUser(SPWorkItemCollection workItems, int userId, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		throw new NotSupportedException();
	}

	internal void GetWorkItemsForUser(SPWorkItemCollection workItems, Guid siteId, int userId, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		if (siteId == Guid.Empty)
		{
			throw new ArgumentException(null, "siteId");
		}
		if (userId < 0)
		{
			throw new ArgumentException(null, "userId");
		}
		dwColCount = 0u;
		dwRowCount = 0u;
		varWorkItems = null;
		if (SupportsGetRunnableWorkItemsForUser)
		{
			GetWorkItems(workItems, siteId, userId, out dwColCount, out dwRowCount, out varWorkItems);
		}
	}

	void ISPWorkItemHost.GetWorkItemsWithPayload(SPWorkItemCollection workItems, int userId, Guid subType, string textPayload, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		throw new NotSupportedException();
	}

	internal void GetWorkItemsWithPayload(SPWorkItemCollection workItems, Guid siteId, int userId, Guid subType, string textPayload, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		if (siteId == Guid.Empty)
		{
			throw new ArgumentException(null, "siteId");
		}
		if (userId < 0)
		{
			throw new ArgumentException(null, "userId");
		}
		if (string.IsNullOrEmpty(textPayload))
		{
			throw new ArgumentNullException("textPayload");
		}
		dwColCount = 0u;
		dwRowCount = 0u;
		varWorkItems = null;
		if (SupportsGetWorkItemsWithPayload)
		{
			GetWorkItems(workItems, siteId, userId, subType, textPayload, out dwColCount, out dwRowCount, out varWorkItems);
		}
	}

	internal SPContentDatabase(SPDatabaseServiceInstance serviceInstance, string strDatabaseName, string strDatabaseUsername, string strDatabasePassword, int nWarningSiteCount, int nMaximumSiteCount, SPObjectStatus status)
		: base(strDatabaseName, serviceInstance)
	{
		base.Username = strDatabaseUsername;
		base.Password = strDatabasePassword;
		base.Status = status;
		m_nWarningSiteCount = nWarningSiteCount;
		m_nMaximumSiteCount = nMaximumSiteCount;
		((ISupportSnapshotUpgrade)this).SupportsSnapshotUpgrade = true;
	}

	internal SPContentDatabase(SPDatabaseServiceInstance serviceInstance, string strDatabaseName, string strDatabaseUsername, string strDatabasePassword, string strDatabaseFailOverServer, int nWarningSiteCount, int nMaximumSiteCount, SPObjectStatus status, bool bIsSqlAzure)
		: base(strDatabaseName, serviceInstance)
	{
		SetIsSqlAzure(bIsSqlAzure);
		if (!string.IsNullOrEmpty(strDatabaseUsername))
		{
			base.Username = strDatabaseUsername;
			base.Password = strDatabasePassword;
		}
		base.Status = status;
		m_nWarningSiteCount = nWarningSiteCount;
		m_nMaximumSiteCount = nMaximumSiteCount;
		((ISupportSnapshotUpgrade)this).SupportsSnapshotUpgrade = true;
		if (!string.IsNullOrEmpty(strDatabaseFailOverServer))
		{
			AddFailoverServiceInstance(strDatabaseFailOverServer);
		}
	}

	/// <summary>Validates the state of the content database before persisting it.</summary>
	protected override void Validate()
	{
		base.Validate();
		if (m_nWarningSiteCount < 0 || m_nMaximumSiteCount < 0 || m_nMaximumSiteCount <= m_nWarningSiteCount || m_nMaximumSiteCount < m_nCurrentSiteCount)
		{
			throw new SPException(SPResource.GetString("CapacitySettingsOutOfRange"));
		}
	}

	public static bool AreContentDatabasesCompatibleForCopy(SPContentDatabase sourceContentDatabase, SPContentDatabase targetContentDatabase)
	{
		if (sourceContentDatabase == null)
		{
			throw new ArgumentNullException("sourceContentDatabase");
		}
		if (targetContentDatabase == null)
		{
			throw new ArgumentNullException("targetContentDatabase");
		}
		if (!targetContentDatabase.IsValidSchemaForRestore(sourceContentDatabase.SchemaVersion))
		{
			ULS.SendTraceTag(5018322u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Schema version of source database {0} is not compatible with the target DB version {1}", sourceContentDatabase.SchemaVersion, targetContentDatabase.SchemaVersion);
			return false;
		}
		try
		{
			Dictionary<Type, Version> dictionary = new Dictionary<Type, Version>();
			foreach (SPContentDatabaseExtension item in (IEnumerable<SPContentDatabaseExtension>)sourceContentDatabase.DatabaseExtensions)
			{
				dictionary.Add(item.GetType(), item.Version);
			}
			SPSqlPartitionManager sPSqlPartitionManager = new SPSqlPartitionManager(targetContentDatabase.GetSchemasIncludingExtensions(), new SPLog("BACKUP"));
			sPSqlPartitionManager.VerifyExtensionVersions(targetContentDatabase, dictionary);
			return true;
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(5018323u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Exception while checking extension versions: {0}", ex);
			return false;
		}
	}

	internal bool IsValidSchemaForRestore(Version restoreVer)
	{
		if (restoreVer > SchemaVersion)
		{
			return false;
		}
		foreach (SPContentDatabaseAction item in Microsoft.SharePoint.Upgrade.SPUtility.GetActionsBySequence<SPContentDatabaseSequence, SPContentDatabaseAction>())
		{
			TargetSchemaVersionAttribute versionAttribute = item.VersionAttribute;
			if (restoreVer < versionAttribute.TargetSchemaVersion && versionAttribute.TargetSchemaVersion <= SchemaVersion && versionAttribute.BreaksSerialization)
			{
				ULS.SendTraceTag(4468953u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Content Database Upgrade Action {0} is unsafe because it breaks serialization.", versionAttribute.TargetSchemaVersion);
				return false;
			}
		}
		return true;
	}

	internal void RenameHostHeaderSite(Guid siteId, string newHostHeader)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RenameHostHeaderSite(siteId, newHostHeader);
		try
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", "http://" + newHostHeader), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	internal void SetZoneForHostHeaderSiteUrl(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone)
	{
		string authority = hostHeaderSiteUri.Authority;
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetZoneForUrl(siteId, authority, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone);
		try
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", "http://" + authority), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	internal void AddUrlToHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, string appSiteDomainId, bool overwrite)
	{
		string authority = hostHeaderSiteUri.Authority;
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_AddUrlToSite(siteId, authority, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone, appSiteDomainId, overwrite);
		try
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", "http://" + authority), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	internal void RemoveUrlFromHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri)
	{
		string authority = hostHeaderSiteUri.Authority;
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RemoveUrlFromSite(siteId, authority, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme));
		try
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", "http://" + authority), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	private void RestoreInclusions(SPWebApplication application)
	{
		if (!m_IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
		ULS.SendTraceTag(1920625525u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Restoring inclusions to web application {0} based on the sites in the content database {1}.", application.Name, base.Name);
		try
		{
			Dictionary<string, int> dictionary = new Dictionary<string, int>();
			Dictionary<string, int> dictionary2 = new Dictionary<string, int>();
			Dictionary<string, int> dictionary3 = new Dictionary<string, int>();
			Dictionary<string, int> dictionary4 = new Dictionary<string, int>();
			ULS.SendTraceTag(1920625526u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Checking the database for typical and host header sites.");
			using (SqlCommand sqlCommand = new SqlCommand("SELECT Webs.FullUrl, Sites.HostHeader FROM Webs INNER JOIN Sites ON Webs.SiteId = Sites.Id WHERE ParentWebId IS NULL"))
			{
				sqlCommand.CommandType = CommandType.Text;
				using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
				while (sqlDataReader.Read())
				{
					string text = sqlDataReader.GetString(0);
					bool flag = !sqlDataReader.IsDBNull(1);
					int num = text.LastIndexOf('/');
					if (num != -1)
					{
						string key = text.Substring(0, num);
						int value = 0;
						if (flag)
						{
							dictionary3.TryGetValue(key, out value);
							value = (dictionary3[key] = value + 1);
						}
						else
						{
							dictionary.TryGetValue(key, out value);
							value = (dictionary[key] = value + 1);
						}
					}
					if (flag)
					{
						dictionary4[text] = 1;
					}
					else
					{
						dictionary2[text] = 1;
					}
				}
			}
			ULS.SendTraceTag(1920625527u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Restoring inclusions to the web applcation {0}, based on the sites in the content database {1}.", application.Name, base.Name);
			RestoreInclusions(application.Prefixes, dictionary, dictionary2);
			ULS.SendTraceTag(1920625528u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Restoring global host header inclusions, based on the sites in the content database {0}.", application.Name, base.Name);
			RestoreInclusions(application.WebService.HostHeaderPrefixes, dictionary3, dictionary4);
		}
		catch (Exception ex)
		{
			ULSEvent.eventULS5765.Send(SPResource.GetString("UnableToRestoreInclusions", application.Name, base.Name));
			ULS.SendTraceTag(929445430u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Inclusion restoration failed with the following error: {0}", ex.ToString());
		}
	}

	private void RestoreInclusions(SPPrefixCollection prefixes, Dictionary<string, int> possibleWildcards, Dictionary<string, int> siteNames)
	{
		ULS.SendTraceTag(929445428u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Restoring wildcard inclusions.");
		bool flag = false;
		foreach (KeyValuePair<string, int> possibleWildcard in possibleWildcards)
		{
			if (possibleWildcard.Value > 1)
			{
				string key = possibleWildcard.Key;
				if (!prefixes.Contains(key) && !siteNames.ContainsKey(key))
				{
					prefixes.AddInternal(key, SPPrefixType.WildcardInclusion);
					flag = true;
				}
			}
		}
		ULS.SendTraceTag(929445429u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Restoring explicit inclusions.");
		foreach (KeyValuePair<string, int> siteName in siteNames)
		{
			string key2 = siteName.Key;
			int num = key2.LastIndexOf('/');
			if (num != -1)
			{
				string text = key2.Substring(0, num);
				if (prefixes.Contains(text) && prefixes.GetPrefixType(text) == SPPrefixType.WildcardInclusion)
				{
					continue;
				}
			}
			if (!prefixes.Contains(key2) && (!prefixes.Contains(string.Empty) || prefixes.GetPrefixType(string.Empty) != SPPrefixType.WildcardInclusion))
			{
				prefixes.AddInternal(key2, SPPrefixType.ExplicitInclusion);
				flag = true;
			}
		}
		if (flag)
		{
			prefixes.UpdateParent();
		}
	}

	public void RefreshSitesInConfigurationDatabase()
	{
		RefreshSitesInConfigurationDatabase(null);
	}

	internal void RefreshSitesInConfigurationDatabase(SPDatabase sitemapProviderDb)
	{
		if (!SkipOrphanCheck)
		{
			if (WebApplication != null && m_IsAttachedToFarm)
			{
				RegisterDatabaseToSiteMapDatabase(SPFarm.Local.Id, WebApplication.Id, sitemapProviderDb);
			}
			CleanupSiteMap(sitemapProviderDb);
			RestoreSiteMap(WebApplication, resyncMode: true, Guid.Empty, sitemapProviderDb);
			if (PromoteProperties())
			{
				Update();
			}
		}
	}

	internal void RestoreSiteMap(SPWebApplication application)
	{
		RestoreSiteMap(application, resyncMode: false);
	}

	internal void RestoreSiteMap(SPWebApplication application, bool resyncMode)
	{
		RestoreSiteMap(application, resyncMode, Guid.Empty);
	}

	public void RestoreSiteMap(SPWebApplication application, bool resyncMode, Guid restoreSiteId)
	{
		if (application.IsAdministrationWebApplication)
		{
			SPConfigurationDatabase configurationDatabase = SPWebService.ContentService.ConfigurationDatabase;
			RestoreSiteMap(application, resyncMode, restoreSiteId, configurationDatabase);
		}
		else
		{
			RestoreSiteMap(application, resyncMode, restoreSiteId, null);
		}
	}

	internal void RestoreSiteMap(SPWebApplication application, bool resyncMode, Guid restoreSiteId, SPDatabase sitemapProviderDb)
	{
		if (!m_IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
		ULS.SendTraceTag(929445431u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Restoring the site map from the content database {0}.", base.Name);
		if (restoreSiteId == Guid.Empty)
		{
			RestoreInclusions(application);
		}
		bool isSiteRestoreCapable = IsSiteRestoreCapable;
		string cmdText = ((!isSiteRestoreCapable) ? "\r\n            IF (EXISTS (SELECT id FROM syscolumns\r\n                WHERE id = object_id(N'[dbo].[Sites]') AND\r\n                    name='SubscriptionId'))\r\n            BEGIN            \r\n                exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            ELSE IF (EXISTS (SELECT id FROM syscolumns\r\n                WHERE id = object_id(N'[dbo].[Sites]') AND\r\n                    name='SiteGroupId'))\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, S.SiteGroupId, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            ELSE\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, NULL, S.HostHeader, W.FullUrl, S.BitFlags FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END\r\n            " : "\r\n            IF EXISTS (SELECT * FROM sysobjects WHERE id = object_id(N'[dbo].[AllSites]') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\n            BEGIN\r\n                IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='AppHostHeader'))\r\n                BEGIN\r\n                    IF @SiteIdParam is NULL\r\n                    BEGIN\r\n                        exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, S.AppHostHeader, NULL, NULL, NULL, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'\r\n                    END\r\n                    ELSE\r\n                    BEGIN\r\n                        exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, S.AppHostHeader, NULL, NULL, NULL, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam                    \r\n                    END\r\n                END\r\n                ELSE IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SubscriptionName'))\r\n                BEGIN\r\n                    IF @SiteIdParam is NULL\r\n                    BEGIN\r\n                        IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SiteUrls'))\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, S.SiteUrls, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'                    \r\n                        END\r\n                        ELSE\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'                    \r\n                        END\r\n                    END\r\n                    ELSE\r\n                    BEGIN\r\n                        IF (EXISTS (SELECT id FROM syscolumns WHERE id = object_id(N'[dbo].[AllSites]') AND name='SiteUrls'))\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, S.SiteUrls, S.SourceSiteId FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam\r\n                        END\r\n                        ELSE\r\n                        BEGIN\r\n                            exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, S.SubscriptionName, S.AppSiteDomainId, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL AND S.Id = @SiteId', N'@SiteId uniqueidentifier', @SiteId = @SiteIdParam\r\n                        END\r\n                    END\r\n                END\r\n                ELSE\r\n                BEGIN\r\n                    exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, SD.Restorable, SD.DeletionTime, NULL, NULL, NULL, NULL, NULL FROM AllSites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId LEFT OUTER JOIN SiteDeletion AS SD ON S.Id = SD.SiteId WHERE W.ParentWebId IS NULL'\r\n                END\r\n            END\r\n            ELSE\r\n            BEGIN\r\n                exec sp_executesql N'SELECT S.Id, S.SubscriptionId, S.HostHeader, W.FullUrl, S.BitFlags, NULL, NULL, NULL, NULL, NULL, NULL, NULL FROM Sites AS S INNER JOIN Webs AS W ON S.Id = W.SiteId WHERE W.ParentWebId IS NULL'\r\n            END                    \r\n            ");
		List<SPSqlRowset> list = null;
		using (SqlCommand sqlCommand = new SqlCommand(cmdText))
		{
			if (restoreSiteId != Guid.Empty)
			{
				sqlCommand.Parameters.Add("@SiteIdParam", SqlDbType.UniqueIdentifier).Value = restoreSiteId;
			}
			else
			{
				sqlCommand.Parameters.Add("@SiteIdParam", SqlDbType.UniqueIdentifier).Value = DBNull.Value;
			}
			sqlCommand.CommandType = CommandType.Text;
			list = base.SqlSession.ExecuteReaderWithValues(sqlCommand);
		}
		int num = 0;
		int maximumSiteCount = MaximumSiteCount;
		int warningSiteCount = WarningSiteCount;
		bool flag = false;
		for (int i = 0; i < list[0].RowCount; i++)
		{
			object[] row = list[0].GetRow(i);
			Guid guid = (Guid)row[0];
			if (restoreSiteId != Guid.Empty && restoreSiteId != guid)
			{
				continue;
			}
			Guid siteSubscriptionId;
			if (!(row[1] is DBNull))
			{
				byte[] b = (byte[])row[1];
				siteSubscriptionId = new Guid(b);
			}
			else
			{
				siteSubscriptionId = Guid.Empty;
			}
			bool useHostHeaderAsSiteName;
			string text;
			if (!(row[2] is DBNull))
			{
				useHostHeaderAsSiteName = true;
				uint siteFlags = 0u;
				if (!(row[4] is DBNull))
				{
					siteFlags = (uint)(int)row[4];
				}
				SPHostHeaderSiteUriScheme inputScheme = SPHostHeaderSiteUri.SchemeFromSiteFlags(siteFlags);
				string schemeString = SPHostHeaderSiteUri.GetSchemeString(inputScheme);
				text = schemeString + Uri.SchemeDelimiter + (string)row[2] + '/' + (string)row[3];
			}
			else
			{
				useHostHeaderAsSiteName = false;
				text = '/' + (string)row[3];
			}
			bool flag2 = false;
			bool flag3 = false;
			DateTime deletionTime = DateTime.MinValue;
			if (isSiteRestoreCapable && !(row[5] is DBNull))
			{
				flag2 = true;
				flag3 = (bool)row[5];
				deletionTime = (DateTime)row[6];
				if (!flag3)
				{
					continue;
				}
			}
			string text2 = null;
			string subscriptionName = null;
			string appSiteDomainId = null;
			bool flag4 = false;
			bool flag5 = false;
			if (isSiteRestoreCapable && !(row[7] is DBNull))
			{
				text2 = (string)row[7];
				if (!string.IsNullOrEmpty(text2))
				{
					flag5 = true;
					if (!Microsoft.SharePoint.Utilities.SPUtility.SplitAppSiteDomainPrefix(text2, ref subscriptionName, ref appSiteDomainId))
					{
						ULS.SendTraceTag(1628126u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Splitting the AppSiteDomainPrefix using {0} failed.", text2);
						Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1628127u, ULSCat.msoulscat_WSS_Topology, "InvalidArgumentText", "AppSiteDomainPrefix");
					}
				}
			}
			if (isSiteRestoreCapable && !(row[8] is DBNull))
			{
				if (flag5)
				{
					ULS.SendTraceTag(1628128u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "The AppSiteDomainPrefix column and the SubscriptionName column exist at the same time. This content db schema is unexpected");
					Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1628129u, ULSCat.msoulscat_WSS_Topology, "InvalidArgumentText", "SubscriptionName");
				}
				subscriptionName = (string)row[8];
			}
			if (isSiteRestoreCapable && !(row[9] is DBNull))
			{
				if (flag5)
				{
					ULS.SendTraceTag(1628130u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "The AppSiteDomainPrefix column and the AppSiteDomainId column exist at the same time. This content db schema is unexpected");
					Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(1628131u, ULSCat.msoulscat_WSS_Topology, "InvalidArgumentText", "AppSiteDomainId");
				}
				appSiteDomainId = (string)row[9];
			}
			List<SPSiteUrl> siteUrls = null;
			if (isSiteRestoreCapable && !(row[10] is DBNull))
			{
				siteUrls = SiteUrlsStr2Lst((string)row[10], (string)row[3]);
			}
			Guid? guid2 = null;
			if (isSiteRestoreCapable && !(row[11] is DBNull))
			{
				guid2 = (Guid)row[11];
			}
			if (!flag2)
			{
				num++;
			}
			if (MaximumSiteCount <= num || WarningSiteCount <= num)
			{
				flag = true;
				MaximumSiteCount = Math.Max(MaximumSiteCount, num + 1000);
				WarningSiteCount = Math.Max(WarningSiteCount, num + 500);
				Update();
			}
			try
			{
				if (!flag2 || base.ConfigurationDatabase.GetDeletedSite(this, guid, sitemapProviderDb) == null)
				{
					base.ConfigurationDatabase.CreateSite(application, this, text, guid, siteSubscriptionId, useHostHeaderAsSiteName, flag2, deletionTime, subscriptionName, appSiteDomainId, siteUrls, resyncMode, sitemapProviderDb);
					if (guid2.HasValue)
					{
						base.ConfigurationDatabase.SetSourceSiteId(guid, guid2.Value, sitemapProviderDb);
					}
				}
			}
			catch (Exception ex)
			{
				ULSEvent.eventULS5435.Send(SPResource.GetString(CultureInfo.InvariantCulture, "UnableToRestoreSiteDuringReattach", text, guid, base.Name, base.ServiceInstance.NormalizedDataSource, ex.Message));
				if (restoreSiteId != Guid.Empty)
				{
					throw;
				}
			}
		}
		if (flag)
		{
			MaximumSiteCount = maximumSiteCount;
			WarningSiteCount = warningSiteCount;
			Update();
		}
		UpdateSiteSubscriptionSettings();
	}

	private void UpdateSiteSubscriptionSettings()
	{
		if (SPSiteSubscriptionSettingsManager.Local == null)
		{
			return;
		}
		List<Guid> list = new List<Guid>();
		try
		{
			using SqlCommand sqlCommand = new SqlCommand(sqlGetTenantAdminSites);
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				if (guid != Guid.Empty)
				{
					list.Add(guid);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2402134u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Error querying content db (id:{0}) to get tenant admin sites. Exception details: {1}", DatabaseId, ex.ToString());
			throw ex;
		}
		foreach (Guid item in list)
		{
			try
			{
				using SPSite sPSite = new SPSite(item);
				SPTenantAdmin.SetTenantAdministrationSiteId(sPSite.SiteSubscription, item);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2402135u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Cannot update the site subscription property 'TenantAdministrationSiteId for tenant admin site (id:{0}), Exception details: {1}.", item, ex2.ToString());
				if (Microsoft.SharePoint.Utilities.SPUtility.FIsFatalException(ex2))
				{
					throw ex2;
				}
			}
		}
	}

	private static List<SPSiteUrl> SiteUrlsStr2Lst(string siteUrls, string path)
	{
		if (string.IsNullOrWhiteSpace(siteUrls))
		{
			return null;
		}
		List<SPSiteUrl> list = new List<SPSiteUrl>();
		string[] array = siteUrls.Split(';');
		foreach (string text in array)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				continue;
			}
			string[] array2 = text.Split(',');
			if (array2.Length == 4)
			{
				byte zone = byte.Parse(array2[0].Trim());
				string text2 = array2[1].Trim();
				if (!text2.Equals(Uri.UriSchemeHttp) && !text2.Equals(Uri.UriSchemeHttps))
				{
					throw new ArgumentException("Invalid Uri scheme in SiteUrls column");
				}
				string text3 = array2[2].Trim();
				string appSiteDomainId = array2[3].Trim();
				SPSiteUrl sPSiteUrl = new SPSiteUrl();
				sPSiteUrl.Url = new Uri(text2 + Uri.SchemeDelimiter + text3 + '/' + path);
				sPSiteUrl.Zone = SPSiteUrl.GetZoneFromByte(zone);
				sPSiteUrl.AppSiteDomainId = appSiteDomainId;
				list.Add(sPSiteUrl);
			}
		}
		return list;
	}

	internal void CleanupSiteMap()
	{
		CleanupSiteMap(null);
	}

	internal void CleanupSiteMap(SPDatabase sitemapProviderDb)
	{
		if (!m_IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
		ULS.SendTraceTag(862400873u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Deleting sites from the site maps table that are not in content database {0}.", base.Name);
		Guid id = WebApplication.Id;
		_ = base.Id;
		SPDatabase sPDatabase = null;
		sPDatabase = ((!(sitemapProviderDb != null)) ? SPWebService.ContentService.InternalSiteMapProviderDatabase : sitemapProviderDb);
		string cmdText = "\r\nSELECT \r\n    SM.Id, SM.Path, SM.DeleteTransactionId\r\nFROM \r\n    dbo.DatabaseRegistration AS DR WITH (FORCESEEK,INDEX=IX_DatabaseRegistration_DatabaseId_FarmId_ApplicationId)\r\nINNER JOIN \r\n    dbo.SiteMap AS SM WITH (FORCESEEK,INDEX=IX_SiteMap_DatabaseId_DeletionTime)\r\nON \r\n    SM.DatabaseId = DR.DatabaseId\r\nWHERE \r\n    DR.DatabaseId=@DatabaseId AND DR.FarmId=@FarmId AND DR.ApplicationId=@ApplicationId\r\nOPTION (FORCE ORDER)\r\n";
		string cmdText2 = "\r\nSELECT \r\n    SiteMap.Id, SiteMap.Path, SiteMap.DeleteTransactionId \r\nFROM \r\n    SiteMap \r\nWHERE \r\n    SiteMap.ApplicationId=@ApplicationId AND SiteMap.DatabaseId=@DatabaseId AND @FarmId=@FarmId\r\n";
		SPSqlRowset sPSqlRowset = null;
		using (SqlCommand sqlCommand = ((sPDatabase is SPSiteMapDatabase) ? new SqlCommand(cmdText) : new SqlCommand(cmdText2)))
		{
			sqlCommand.Parameters.Add("@ApplicationId", SqlDbType.UniqueIdentifier).Value = id;
			sqlCommand.Parameters.Add("@DatabaseId", SqlDbType.UniqueIdentifier).Value = base.Id;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = SPFarm.Local.Id;
			sqlCommand.CommandType = CommandType.Text;
			sPSqlRowset = sPDatabase.SqlSession.ExecuteReaderWithValues(sqlCommand)[0];
		}
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		for (int i = 0; i < sPSqlRowset.RowCount; i++)
		{
			object[] row = sPSqlRowset.GetRow(i);
			Guid guid = (Guid)row[0];
			string text = (string)row[1];
			byte[] array = (byte[])row[2];
			long num = 0L;
			byte[] array2 = array;
			foreach (byte b in array2)
			{
				num = (num << 8) | b;
			}
			if (!SiteExists(guid, num != 0))
			{
				ULS.SendTraceTag(862400877u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, SPResource.GetString("SyncDeleteSite", text));
				if (!dictionary.ContainsKey(guid))
				{
					dictionary.Add(guid, text);
				}
			}
		}
		foreach (Guid key in dictionary.Keys)
		{
			try
			{
				base.ConfigurationDatabase.RemoveSite(key, base.Id, sitemapProviderDb);
			}
			catch (Exception ex)
			{
				ULSEvent.eventULS8055.Send(SPResource.GetString("UnableToDeleteSiteDuringResync", dictionary[key], key, base.Name, base.ServiceInstance.NormalizedDataSource, ex.Message));
			}
		}
	}

	public void ForceDeleteSite(Guid siteId, bool gradualDelete, bool restorable)
	{
		ForceDeleteSite(siteId, gradualDelete, restorable, updateSiteMap: true, deleteIsForMigration: false);
	}

	public void ForceDeleteSite(Guid siteId, bool gradualDelete, bool restorable, bool updateSiteMap)
	{
		ForceDeleteSite(siteId, gradualDelete, restorable, updateSiteMap, deleteIsForMigration: false);
	}

	public void ForceDeleteSite(Guid siteId, bool gradualDelete, bool restorable, bool updateSiteMap, bool deleteIsForMigration)
	{
		if (restorable && (!IsSiteRestoreCapable || !gradualDelete))
		{
			throw new NotSupportedException();
		}
		if (WebApplication != null)
		{
			DatabaseExtensions.ExecuteForAllExtensions(delegate(SPContentDatabaseExtension extension)
			{
				extension.PreSiteDelete(siteId, base.Id, WebApplication.Id, gradualDelete, deleteIsForMigration);
			});
		}
		if (gradualDelete)
		{
			SPStoredProceduresContent.tvpArrayOfStrings ExtensionDeleteSprocs;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteSiteAsync(siteId, restorable, deleteIsForMigration, out ExtensionDeleteSprocs, null, false);
			if (!SupportsDeferSiteDeleteEvent)
			{
				sPSqlCommand.Parameters.RemoveAt("@DeferSiteDeleteEvent");
			}
			foreach (SPContentDatabaseExtension item in (IEnumerable<SPContentDatabaseExtension>)DatabaseExtensions)
			{
				if (!string.IsNullOrEmpty(item.SiteDeletionStoredProcedureName))
				{
					ExtensionDeleteSprocs.Add(item.SiteDeletionStoredProcedureName);
				}
			}
			sPSqlCommand.CommandTimeout = 0;
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		else
		{
			SPStoredProceduresContent.tvpArrayOfStrings ExtensionDeleteSprocs2;
			using SPSqlCommand sPSqlCommand2 = SPStoredProceduresContent.proc_DeleteSite(siteId, 0, deleteIsForMigration, out ExtensionDeleteSprocs2);
			foreach (SPContentDatabaseExtension item2 in (IEnumerable<SPContentDatabaseExtension>)DatabaseExtensions)
			{
				if (!string.IsNullOrEmpty(item2.SiteDeletionStoredProcedureName))
				{
					ExtensionDeleteSprocs2.Add(item2.SiteDeletionStoredProcedureName);
				}
			}
			sPSqlCommand2.CommandTimeout = 0;
			base.SqlSession.ExecuteNonQuery(sPSqlCommand2);
		}
		if (IsAttachedToFarm && updateSiteMap)
		{
			if (restorable)
			{
				base.ConfigurationDatabase.RecycleSite(siteId, base.Id);
			}
			else
			{
				base.ConfigurationDatabase.RemoveSite(siteId, base.Id);
			}
		}
	}

	internal void ForceGradualDeleteAllSitesExcept(Guid[] siteIds)
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPStoredProceduresContent.tvpArrayOfGuids SiteIds;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteAllSitesBut(out SiteIds);
		foreach (Guid guidValue in siteIds)
		{
			SiteIds.Add(guidValue);
		}
		bool bindRequestGuid = base.SqlSession.BindRequestGuid;
		try
		{
			if (!Supports_proc_DeleteAllSitesButV2)
			{
				base.SqlSession.BindRequestGuid = false;
			}
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		finally
		{
			base.SqlSession.BindRequestGuid = bindRequestGuid;
		}
	}

	public void ForceGradualDeleteSites(Guid[] siteIds)
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPStoredProceduresContent.tvpArrayOfGuids SiteIds;
		SPStoredProceduresContent.tvpArrayOfStrings ExtensionDeleteSprocs;
		if (Supports_proc_GradualDeleteSites)
		{
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GradualDeleteSites(out SiteIds, out ExtensionDeleteSprocs, null))
			{
				foreach (Guid guidValue in siteIds)
				{
					SiteIds.Add(guidValue);
				}
				base.SqlSession.ExecuteNonQuery(sPSqlCommand);
				return;
			}
		}
		using SPSqlCommand sPSqlCommand2 = new SPSqlCommand();
		sPSqlCommand2.SetQuery("\r\n            DECLARE Delete_Sites_Cursor CURSOR LOCAL FAST_FORWARD READ_ONLY FOR\r\n            SELECT\r\n                GuidValue\r\n            FROM\r\n                @SiteIds\r\n            DECLARE @siteId UNIQUEIDENTIFIER\r\n            OPEN Delete_Sites_Cursor\r\n            FETCH NEXT FROM Delete_Sites_Cursor INTO @siteId;\r\n            WHILE @@FETCH_STATUS = 0\r\n            BEGIN\r\n                EXEC proc_DeleteSiteAsync @siteId, 0, 1\r\n                FETCH NEXT FROM Delete_Sites_Cursor INTO @siteId\r\n            END\r\n            CLOSE Delete_Sites_Cursor\r\n            DEALLOCATE Delete_Sites_Cursor");
		SPStoredProceduresContent.tvpArrayOfGuids tvpArrayOfGuids = new SPStoredProceduresContent.tvpArrayOfGuids(sPSqlCommand2, "@SiteIds");
		foreach (Guid guidValue2 in siteIds)
		{
			tvpArrayOfGuids.Add(guidValue2);
		}
		base.SqlSession.ExecuteNonQuery(sPSqlCommand2);
	}

	public void ForceGradualDeleteSites(Guid[] siteIds, int daysToRetain)
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		if (Supports_proc_DelayedSiteDeletion)
		{
			int value = ((WebApplication.RecycleBinRetentionPeriod > daysToRetain) ? (WebApplication.RecycleBinRetentionPeriod - daysToRetain) : 0);
			SPStoredProceduresContent.tvpArrayOfGuids SiteIds;
			SPStoredProceduresContent.tvpArrayOfStrings ExtensionDeleteSprocs;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GradualDeleteSites(out SiteIds, out ExtensionDeleteSprocs, value);
			foreach (Guid guidValue in siteIds)
			{
				SiteIds.Add(guidValue);
			}
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
			return;
		}
		ForceGradualDeleteSites(siteIds);
	}

	internal bool SiteExists(Guid id, bool? bDeleted)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SiteCollectionExists(id, bDeleted);
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		int returnValue = sPSqlCommand.ReturnValue;
		if (returnValue == 1)
		{
			return true;
		}
		return false;
	}

	internal void LogChange(Guid siteId, SPChangeCollection.SPChangeTypeSQL type, SPChangeCollection.SPChangeObjectType o, int? Int0 = null)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_LogChange(siteId, null, null, null, null, null, Int0, null, (int)type, (int)o, null, null, null, null, null, Microsoft.SharePoint.Utilities.SPUtility.GetCurrentThreadUserLogin(fFallbackToEnv: true));
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	internal void LogRestoreEvent()
	{
		if (!m_IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
		try
		{
			LogChange(Guid.Empty, SPChangeCollection.SPChangeTypeSQL.Restore, SPChangeCollection.SPChangeObjectType.Site);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(3543266u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Fail to log a restore event in database {0} with error {1}", this, ex.Number);
			if (ex != null && (ex.Number == 3906 || ex.Number == 40682))
			{
				ULS.SendTraceTag(1667445862u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Fail to log a restore event in a read-only database {0}", this);
				return;
			}
			throw;
		}
	}

	internal void FlushChangeLog()
	{
		if (!base.Exists)
		{
			return;
		}
		string cmdText = null;
		Version version = new Version(15, 0, 55, 0);
		if (SchemaVersion < version)
		{
			cmdText = "\r\n                        DECLARE @ChangesDeleted int\r\n                        SET @ChangesDeleted = -1\r\n\r\n                        WHILE (@ChangesDeleted <> 0)\r\n                        BEGIN\r\n                            EXEC dbo.proc_DeleteChanges -1, NULL, @ChangesDeleted OUTPUT\r\n                        END\r\n                    \r\n                        DELETE FROM [TimerLock]";
		}
		using SqlCommand command = ((SchemaVersion < version) ? new SqlCommand(cmdText) : ((SqlCommand)SPStoredProceduresContent.proc_FlushChangeLog()));
		try
		{
			base.SqlSession.ExecuteNonQuery(command);
		}
		catch (SqlException ex)
		{
			if (ex != null && ex.Number == 3906)
			{
				ULS.SendTraceTag(1667445863u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Fail to flush change logs in a read-only database {0} on {1}", base.Name, Server);
				return;
			}
			throw;
		}
	}

	internal void DemoteProperties()
	{
		XmlDocument stateXml = GetStateXml(isDemote: true);
		if (stateXml.DocumentElement.ChildNodes.Count > 0)
		{
			SetDatabaseInformation("SPObject", stateXml.DocumentElement.OuterXml);
		}
	}

	internal bool PromoteProperties()
	{
		string databaseInformation = GetDatabaseInformation("SPObject");
		if (!string.IsNullOrEmpty(databaseInformation))
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(databaseInformation)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			SetStateXml(xmlDocument);
			return true;
		}
		return false;
	}

	internal void SetDatabaseInformation(string name, string value)
	{
		EnsureAttachedToFarm();
		try
		{
			_ = base.SqlSession;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetDatabaseInformation(name, value);
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException)
		{
		}
	}

	internal string GetDatabaseInformation(string name)
	{
		string text = null;
		int num = 6;
		do
		{
			try
			{
				using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetDatabaseInformation(name);
				using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
				if (sqlDataReader.Read())
				{
					if (sqlDataReader.FieldCount == 1 && !sqlDataReader.IsDBNull(0))
					{
						text = sqlDataReader.GetString(0);
					}
					else if (sqlDataReader.FieldCount == 2 && !sqlDataReader.IsDBNull(0))
					{
						string strB = sqlDataReader.GetString(0);
						text = (sqlDataReader.IsDBNull(1) ? null : sqlDataReader.GetString(1));
						if (string.Compare(name, strB, StringComparison.OrdinalIgnoreCase) != 0)
						{
							while (sqlDataReader.Read())
							{
								string text2 = (sqlDataReader.IsDBNull(1) ? null : sqlDataReader.GetString(1));
								text = ((text == null) ? text2 : (text + text2));
							}
						}
					}
				}
				num = 0;
			}
			catch (SqlException ex)
			{
				if (num == 0)
				{
					ULS.SendTraceTag(4302977u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Failed to retrieve the database information {0} for database {1} after retries.  The last exception is: {2}", name, base.Id, ex.ToString());
				}
				else
				{
					Thread.Sleep(10000);
				}
			}
			catch (InvalidOperationException ex2)
			{
				ULS.SendTraceTag(6959305u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Failed to retrieve the database information {0} for database {1}. Exception is: {2}", name, base.Id, ex2.ToString());
				break;
			}
		}
		while (num-- > 0);
		return text;
	}

	internal void UpdateSiteCount(int newValue)
	{
		m_nCurrentSiteCount = newValue;
	}

	internal void RegisterDatabaseToSiteMapDatabase(Guid farmId, Guid applicationId)
	{
		RegisterDatabaseToSiteMapDatabase(farmId, applicationId, null);
	}

	internal void RegisterDatabaseToSiteMapDatabase(Guid farmId, Guid applicationId, SPDatabase sitemapProviderDb)
	{
		SPSiteLookupProvider sPSiteLookupProvider = base.ConfigurationDatabase.SiteLookupProvider;
		if (sitemapProviderDb != null)
		{
			if (sitemapProviderDb is SPSiteMapDatabase)
			{
				sPSiteLookupProvider = new SPSiteMapDatabaseSiteLookupProvider(sitemapProviderDb as SPSiteMapDatabase);
			}
			else if (sitemapProviderDb is SPConfigurationDatabase)
			{
				sPSiteLookupProvider = new SPConfigurationDatabaseSiteLookupProvider(sitemapProviderDb as SPConfigurationDatabase);
			}
		}
		if (sPSiteLookupProvider is ISPSiteLookupProviderSiteMapDatabase iSPSiteLookupProviderSiteMapDatabase)
		{
			ULS.SendTraceTag(4071621u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Registering database {0} of web apllication {1} in farm {2} to sitemap db", base.Id, applicationId, farmId);
			iSPSiteLookupProviderSiteMapDatabase.RegisterContentDatabase(base.Id, farmId, applicationId);
			ULS.SendTraceTag(4071622u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Registered database {0} successfully", base.Id);
		}
	}

	internal void UnregisterDatabaseFromSiteMapDatabase(Guid farmId, Guid applicationId)
	{
		UnregisterDatabaseFromSiteMapDatabase(farmId, applicationId, null);
	}

	internal void UnregisterDatabaseFromSiteMapDatabase(Guid farmId, Guid applicationId, SPDatabase sitemapProviderDb)
	{
		SPSiteLookupProvider sPSiteLookupProvider = base.ConfigurationDatabase.SiteLookupProvider;
		if (sitemapProviderDb != null)
		{
			if (sitemapProviderDb is SPSiteMapDatabase)
			{
				sPSiteLookupProvider = new SPSiteMapDatabaseSiteLookupProvider(sitemapProviderDb as SPSiteMapDatabase);
			}
			else if (sitemapProviderDb is SPConfigurationDatabase)
			{
				sPSiteLookupProvider = new SPConfigurationDatabaseSiteLookupProvider(sitemapProviderDb as SPConfigurationDatabase);
			}
		}
		if (sPSiteLookupProvider is ISPSiteLookupProviderSiteMapDatabase iSPSiteLookupProviderSiteMapDatabase)
		{
			ULS.SendTraceTag(4071623u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Unregistering database {0} of web apllication {1} in farm {2} from sitemap db", base.Id, applicationId, farmId);
			iSPSiteLookupProviderSiteMapDatabase.UnregisterContentDatabase(base.Id, farmId, applicationId);
			ULS.SendTraceTag(4071624u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Unregistering database {0} successfully", base.Id);
		}
	}

	internal bool NeedsRefreshSiteMapOnAttach(Guid farmId, Guid applicationId)
	{
		bool result = true;
		if (base.Farm.ConfigurationDatabase.SiteLookupProvider is ISPSiteLookupProviderSiteMapDatabase iSPSiteLookupProviderSiteMapDatabase)
		{
			Guid foreignFarmId = Guid.Empty;
			Guid foreignApplicationId = Guid.Empty;
			if (!iSPSiteLookupProviderSiteMapDatabase.IsContentDatabaseRegistered(base.Id, farmId, applicationId, out foreignFarmId, out foreignApplicationId))
			{
				ULS.SendTraceTag(4301144u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Database {0} is not registered to SiteMap database during mount.  Register it first ...", base.Id);
				RegisterDatabaseToSiteMapDatabase(farmId, applicationId);
			}
			if (foreignFarmId != Guid.Empty)
			{
				ULS.SendTraceTag(4301145u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Database {0} is registered to the local farm and also another farm {1} and web application {2}", base.Id, foreignFarmId, foreignApplicationId);
				result = false;
			}
		}
		return result;
	}

	private bool NeedsCleanupSiteMapOnDelete(Guid farmId, Guid applicationId)
	{
		bool result = false;
		if (SPConfigurationDatabase.Local.SiteLookupProvider is ISPSiteLookupProviderSiteMapDatabase iSPSiteLookupProviderSiteMapDatabase)
		{
			Guid foreignFarmId = Guid.Empty;
			Guid foreignApplicationId = Guid.Empty;
			if (!iSPSiteLookupProviderSiteMapDatabase.IsContentDatabaseRegistered(base.Id, farmId, applicationId, out foreignFarmId, out foreignApplicationId))
			{
				ULS.SendTraceTag(4301146u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Database {0} is not registered to SiteMap database.  No need to clean up site map data", base.Id);
				result = false;
			}
			else if (foreignFarmId != Guid.Empty)
			{
				ULS.SendTraceTag(4301147u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Database {0} is registered to the local farm and also another farm {1} and web application {2}.  No need to clean up site map data", base.Id, foreignFarmId, foreignApplicationId);
				result = false;
			}
			else
			{
				ULS.SendTraceTag(4301148u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Database {0} is only registered to the local farm.  Need to clean up site map data on DB delete", base.Id);
				result = true;
			}
		}
		return result;
	}

	private void CleanupExtensionMapOnDelete(SPDatabase sitemapProviderDatabase)
	{
		ULS.SendTraceTag(6571349u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "CleanupExtensionMapOnDelete called on database [{0}]", ToString());
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandText = "proc_DeleteExtensionMap";
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@DatabaseId", SqlDbType.UniqueIdentifier).Value = base.Id;
		sitemapProviderDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void RestoreExtensionMap()
	{
		ULS.SendTraceTag(6571350u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "RestoreExtensionMap called on database [{0}]", ToString());
		ISPSiteLookupProviderExtensionMap iSPSiteLookupProviderExtensionMap = base.ConfigurationDatabase.SiteLookupProvider as ISPSiteLookupProviderExtensionMap;
		List<Guid> list = new List<Guid>();
		int countRootSiteCollection = 0;
		Dictionary<Guid, int> dictionary = new Dictionary<Guid, int>();
		int extensionMapFromGlobalSchema = SPServiceDataMap.GetExtensionMapFromGlobalSchema(base.SqlSession, dictionary);
		if (dictionary.Count <= 0)
		{
			return;
		}
		using (SqlCommand sqlCommand = new SqlCommand(SPServiceDsnSqlstr.QuerySites))
		{
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
			sqlDataReader.NextResult();
			if (sqlDataReader.Read())
			{
				countRootSiteCollection = sqlDataReader.GetInt32(0);
			}
		}
		iSPSiteLookupProviderExtensionMap.RestoreExtensionMap(dictionary, base.Id, extensionMapFromGlobalSchema, countRootSiteCollection);
	}

	private void CleanupSiteMapDataOnDelete(SPDatabase sitemapProviderDatabase)
	{
		if (sitemapProviderDatabase is SPSiteMapDatabase)
		{
			using (SqlCommand sqlCommand = new SqlCommand("\r\n                    BEGIN TRANSACTION\r\n                    DELETE FROM dbo.SiteMap WHERE DatabaseId=@DatabaseId\r\n                    DELETE FROM dbo.SiteCounts WHERE DatabaseId=@DatabaseId\r\n                    COMMIT TRANSACTION"))
			{
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.Parameters.Add("@DatabaseId", SqlDbType.UniqueIdentifier).Value = base.Id;
				sitemapProviderDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
				return;
			}
		}
		using SqlCommand sqlCommand2 = new SqlCommand("DELETE FROM dbo.SiteCounts WHERE DatabaseId=@DatabaseId");
		sqlCommand2.CommandType = CommandType.Text;
		sqlCommand2.Parameters.Add("@DatabaseId", SqlDbType.UniqueIdentifier).Value = base.Id;
		sitemapProviderDatabase.SqlSession.ExecuteNonQuery(sqlCommand2);
	}

	internal bool ContainsSiteOrWeb(Guid siteId, Guid webId)
	{
		string text;
		string text2;
		if (IsSiteRestoreCapable)
		{
			text = "IF EXISTS(SELECT * FROM AllSites WHERE Id = @SiteId) BEGIN SET @ReturnValue = 1; RETURN; END;";
			text2 = "IF EXISTS(SELECT * FROM AllWebs WHERE Id = @WebId) BEGIN SET @ReturnValue = 2; RETURN; END;";
		}
		else
		{
			text = "IF EXISTS(SELECT * FROM Sites WHERE Id = @SiteId) BEGIN SET @ReturnValue = 1; RETURN; END;";
			text2 = "IF EXISTS(SELECT * FROM Webs WHERE Id = @WebId) BEGIN SET @ReturnValue = 2; RETURN; END;";
		}
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.Text;
		sqlCommand.CommandText = text + text2 + "SET @ReturnValue = 0;";
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = siteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = webId;
		base.SqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlParameter.Value switch
		{
			0 => false, 
			1 => true, 
			2 => true, 
			_ => false, 
		};
	}

	/// <summary>Adds the content database to the backup/restore job. This method implements the <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.AddBackupObjects(Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject)" /> method defined in the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface. The <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> class can be backed up and restored and must therefore implement the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface, but this method is only intended to be callable from Windows SharePoint Services catastrophic backup and restore infrastructure code.</summary>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> object from the parent of the object.</param>
	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPDescription", SPResource.GetString("ContentDatabaseDescription"));
		sPBackupRestoreObject.AddSPPersistedChildren();
	}

	/// <summary>Called before the content database backup begins. This method implements the <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnPrepareBackup(System.Object,Microsoft.SharePoint.Administration.Backup.SPBackupInformation)" /> method defined in the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface. The <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> class can be backed up and restored and must therefore implement the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface, but this method is only intended to be callable from Windows SharePoint Services catastrophic backup and restore infrastructure code.</summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">An <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object that represents the content database that is being backed up.</param>
	/// <param name="info">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupInformation" /> object that contains data about the event. </param>
	public override bool OnPrepareBackup(object sender, SPBackupInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		bool result = base.OnPrepareBackup(sender, info);
		SPWebApplication sPWebApplication = null;
		if (info.Parent != null)
		{
			sPWebApplication = info.Parent.IBackupRestore as SPWebApplication;
		}
		if (sPWebApplication != null)
		{
			info.SetParameter("Url", sPWebApplication.GetResponseUri(SPUrlZone.Default).ToString());
		}
		if (sPWebApplication != null && sPWebApplication is SPAdministrationWebApplication)
		{
			info.SetParameter("IsAdministrationContentDatabase", "true");
			CanSelectForRestore = false;
		}
		return result;
	}

	private bool RestoreConfigDbOnly(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		bool flag = true;
		SPRestore sPRestore = (SPRestore)info.BackupRestore;
		SPRestoreSettings restoreSettings = sPRestore.RestoreSettings;
		string parameter = info.GetParameter("ServerId");
		string parameter2 = info.GetParameter("InstanceId");
		if (!restoreSettings.RestoreConfigurationDatabaseOnly || string.IsNullOrEmpty(parameter) || string.IsNullOrEmpty(parameter2))
		{
			throw new SPException(SPResource.GetString("RestoreConfigurationDatabaseValidationFailed"));
		}
		string name = base.Name;
		SPSqlConnectionString.SplitServerAndInstance(base.SqlBackupRestoreHelper.Server, out var _, out var _);
		SqlConnection.ClearAllPools();
		flag = base.SqlBackupRestoreHelper.Run(info);
		if (!VerifyRestoreStatus(info))
		{
			SPSqlRestoreHelper sPSqlRestoreHelper = base.SqlBackupRestoreHelper as SPSqlRestoreHelper;
			sPSqlRestoreHelper.RemoveSingleUserMode();
		}
		VerifyRestoreStatus(info);
		string serverAndInstance = base.SqlBackupRestoreHelper.Server;
		if (base.SqlBackupRestoreHelper.HasNewServer)
		{
			serverAndInstance = base.SqlBackupRestoreHelper.NewServer;
		}
		if (info.RestoreMethod == SPRestoreMethodType.New)
		{
			info.Rename();
		}
		SPSqlConnectionString.SplitServerAndInstance(serverAndInstance, out var server2, out var instance2);
		SPBackupRestoreObject sPBackupRestoreObject = null;
		foreach (SPBackupRestoreObject child in info.BackupRestoreRoot.Children)
		{
			if (child.IBackupRestore is SPConfigurationDatabase)
			{
				sPBackupRestoreObject = child;
				break;
			}
		}
		if (sPBackupRestoreObject == null)
		{
			throw new SPException("Cannot find ConfigDb");
		}
		SPRestore sPRestore2 = info.BackupRestore as SPRestore;
		string normalizedDataSource = SPSqlConnectionString.GetNormalizedDataSource(sPRestore2.ConnectionConfigDatabase.Server, sPRestore2.ConnectionConfigDatabase.Instance);
		sPRestore2.ConnectionAdminDatabase = new SPSqlConnectionString(server2, instance2, base.Name, base.Username, base.Password);
		SPConfigurationDatabase sPConfigurationDatabase = (SPConfigurationDatabase)sPBackupRestoreObject.IBackupRestore;
		SPSqlBackupRestoreConnection sPSqlBackupRestoreConnection = new SPSqlBackupRestoreConnection(normalizedDataSource, sPConfigurationDatabase.Name, sPConfigurationDatabase.Username, sPConfigurationDatabase.Password);
		sPSqlBackupRestoreConnection.ConnectDatabase();
		using SqlCommand sqlCommand = SPSqlHelper.RenameAdminDatabase(name, base.Name);
		info.Log(sqlCommand);
		sqlCommand.Connection = sPSqlBackupRestoreConnection.Connection;
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
			if (!sqlDataReader.HasRows || !sqlDataReader.Read())
			{
				throw new SPException("Read failed");
			}
			int @int = sqlDataReader.GetInt32(0);
			if (@int != 1)
			{
				throw new SPException("Rename failed");
			}
		}
		finally
		{
			sqlDataReader?.Close();
		}
		return flag;
	}

	/// <summary>Called when restoration of the specified content database begins. This method implements the <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnRestore(System.Object,Microsoft.SharePoint.Administration.Backup.SPRestoreInformation)" /> method defined in the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface. The <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> class can be backed up and restored and must therefore implement the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface, but this method is only intended to be callable from Windows SharePoint Services catastrophic backup and restore infrastructure code.</summary>
	/// <returns>true if successful; otherwise, false.</returns>
	/// <param name="sender">An <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object that represents the content database that is being restored.</param>
	/// <param name="info">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> object that contains data about the event. </param>
	public override bool OnRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		if (info.BackupRestore == null)
		{
			throw new ArgumentNullException("info.BackupRestore");
		}
		SPPersistedObject sPPersistedObject = SPFarm.Local.GetObject(base.Id);
		if ((sPPersistedObject != null && info.RestoreMethod != SPRestoreMethodType.Overwrite) || (sPPersistedObject == null && info.RestoreMethod == SPRestoreMethodType.Overwrite))
		{
			if (sPPersistedObject != null)
			{
				info.Log(SPBackupRestoreLogSeverity.Warning, SPResource.GetString("RestoreContentDatabaseIdExist"));
			}
			info.SetParameter("ChangeDatabaseInformation", "true");
		}
		else
		{
			info.ChangeIdOnRename = false;
		}
		SPRestoreSettings sPRestoreSettings = (SPRestoreSettings)info.BackupRestore.Settings;
		string parameter = info.GetParameter("IsAdministrationContentDatabase");
		if (!string.IsNullOrEmpty(parameter) && parameter == "true")
		{
			SqlConnection.ClearAllPools();
			if (sPRestoreSettings.RestoreConfigurationDatabaseOnly)
			{
				return RestoreConfigDbOnly(sender, info);
			}
			return base.OnRestore(sender, info);
		}
		return base.OnRestore(sender, info);
	}

	/// <summary>Called after the content database has been restored. This method implements the <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnPostRestore(System.Object,Microsoft.SharePoint.Administration.Backup.SPRestoreInformation)" /> method defined in the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface. The <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> class can be backed up and restored and must therefore implement the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> interface, but this method is only intended to be callable from Windows SharePoint Services catastrophic backup and restore infrastructure code. </summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">An <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object that represents the content database that is being restored.</param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> object that contains data about the event. </param>
	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		if (args.BackupRestore == null)
		{
			throw new ArgumentNullException("args.BackupRestore");
		}
		bool result = base.OnPostRestore(sender, args);
		SPWebApplication sPWebApplication = m_WebApplication;
		if (!VerifyRestoreStatus(args))
		{
			args.Log(SPBackupRestoreLogSeverity.Warning, SPResource.GetString("RestoreCannotAttachDatabase"));
			SPSqlRestoreHelper sPSqlRestoreHelper = base.SqlBackupRestoreHelper as SPSqlRestoreHelper;
			sPSqlRestoreHelper.RemoveSingleUserMode();
		}
		if (args.GetParameterAsBool("ChangeDatabaseInformation", defaultValue: false))
		{
			try
			{
				DatabaseId = base.Id;
			}
			catch
			{
			}
		}
		SPRestoreSettings sPRestoreSettings = (SPRestoreSettings)args.BackupRestore.Settings;
		string parameter = args.GetParameter("IsAdministrationContentDatabase");
		bool flag = !string.IsNullOrEmpty(parameter) && parameter == "true";
		if (flag && sPRestoreSettings.RestoreConfigurationDatabaseOnly)
		{
			return true;
		}
		if (args.Parent != null && !args.Parent.CanRestore && args.RestoreMethod == SPRestoreMethodType.New)
		{
			try
			{
				Delete();
			}
			catch
			{
			}
			throw new SPException(SPResource.GetString("RestoreCannotAttachDatabase"));
		}
		if (sPWebApplication == null)
		{
			SPDependantWebApplications sPDependantWebApplications = new SPDependantWebApplications(this);
			using IEnumerator<SPWebApplication> enumerator = sPDependantWebApplications.GetEnumerator();
			if (enumerator.MoveNext())
			{
				SPWebApplication current = enumerator.Current;
				sPWebApplication = current;
			}
		}
		if (sPWebApplication == null)
		{
			string parameter2 = args.GetParameter("Url");
			Uri requestUri = new Uri(parameter2);
			args.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("RestoreFindingWebApplication", parameter2));
			SPWebApplication sPWebApplication2 = SPWebApplication.Lookup(requestUri);
			sPWebApplication = sPWebApplication2;
		}
		if (sPWebApplication != null)
		{
			args.SetParameter("Url", sPWebApplication.GetResponseUri(SPUrlZone.Default).ToString());
			if (sPWebApplication.ContentDatabases[base.Id] != null)
			{
				args.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("DeletingContentDatabase"));
				sPWebApplication.ContentDatabases.Delete(base.Id);
				InvalidateRowVersion();
				Update(ensure: true);
			}
			args.Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("AttachContentDatabase"));
			if (flag && !(sPWebApplication is SPAdministrationWebApplication))
			{
				throw new SPException(SPResource.GetString("RestoreCentralAdminMisMatch"));
			}
			try
			{
				int addFlags = 2;
				sPWebApplication.ContentDatabases.Add(this, provision: true, Guid.Empty, addFlags);
				return result;
			}
			catch
			{
				args.Log(SPBackupRestoreLogSeverity.Warning, SPResource.GetString("ContentDatabaseAttachFailed"));
				throw;
			}
		}
		throw new SPException(SPResource.GetString("RestoreCannotAttachDatabase"));
	}

	/// <param name="args"></param>
	public void OnPreRestore(SPDatabaseSnapshotRestoreEvent args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		try
		{
			base.Status = SPObjectStatus.Offline;
			Update();
		}
		catch
		{
			base.Status = SPObjectStatus.Offline;
			Update();
		}
		Thread.Sleep(g_WaitOfflineStatus);
	}

	/// <param name="args"></param>
	public void OnPostRestore(SPDatabaseSnapshotRestoreEvent args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		SPWebApplication sPWebApplication = WebApplication;
		if (sPWebApplication == null)
		{
			SPDependantWebApplications sPDependantWebApplications = new SPDependantWebApplications(this);
			using IEnumerator<SPWebApplication> enumerator = sPDependantWebApplications.GetEnumerator();
			if (enumerator.MoveNext())
			{
				SPWebApplication current = enumerator.Current;
				sPWebApplication = current;
			}
		}
		if (sPWebApplication == null)
		{
			throw new SPException(SPResource.GetString("RestoreCannotAttachDatabase"));
		}
		RefreshSitesInConfigurationDatabase();
		base.Status = SPObjectStatus.Online;
		LastModifiedTimeForSync = DateTime.Now;
		RestoredTime = DateTime.UtcNow;
		Update(ensure: true);
	}

	public override void Update()
	{
		if (base.Status == SPObjectStatus.Online)
		{
			string text = Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium);
			ULS.SendTraceTag(6348992u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Update to online SPContentDatabase object will cause brief perf degradation. Callstack: {0}", text);
			ULSEvent.eventSPContentDatabaseUpdate.Send(SPSecurity.ProcessName, Process.GetCurrentProcess().Id, text);
		}
		EnsureAttachedToFarm();
		_ = m_SkipObjectCallbackCheck;
		base.Update();
		if (!m_SkipObjectCallbackCheck)
		{
			DemoteProperties();
		}
	}

	/// <summary>Deletes the content database.</summary>
	public override void Delete()
	{
		try
		{
			DatabaseExtensions.ExecuteForAllExtensions(delegate(SPContentDatabaseExtension extension)
			{
				extension.PreDatabaseDelete(this);
			}, noThrow: true);
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(4584034u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Failed to execute PreDatabaseDelete on database extensions with exception: {1}", ex.ToString());
		}
		if (base.ConfigurationDatabase.SiteLookupProvider is SPSiteMapDatabaseSiteLookupProvider)
		{
			try
			{
				if (NeedsCleanupSiteMapOnDelete(SPFarm.Local.Id, (WebApplication == null) ? Guid.Empty : WebApplication.Id))
				{
					CleanupSiteMapDataOnDelete(SPWebService.ContentService.InternalSiteMapProviderDatabase);
					CleanupExtensionMapOnDelete(SPWebService.ContentService.InternalSiteMapProviderDatabase);
				}
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(4301149u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Failed to clean up sitemap data for Database {0} with exception: {1}", base.Id, ex2.ToString());
			}
		}
		else
		{
			CleanupSiteMapDataOnDelete(SPWebService.ContentService.InternalSiteMapProviderDatabase);
			CleanupExtensionMapOnDelete(SPWebService.ContentService.InternalSiteMapProviderDatabase);
		}
		UnregisterDatabaseFromSiteMapDatabase(SPFarm.Local.Id, (WebApplication == null) ? Guid.Empty : WebApplication.Id);
		base.Delete();
		SPSiteCache.ClearAllLookupCaches();
		SPTimerStore.DeleteTargetInstance(base.Id);
	}

	private SPFeatureScope GetFeatureScope(Guid featureId)
	{
		SPFeatureDefinition sPFeatureDefinition = WebApplication.Farm.FeatureDefinitions[featureId];
		if (null == sPFeatureDefinition)
		{
			throw new ArgumentOutOfRangeException(SPResource.GetString("FeatureNotFound", featureId.ToString()));
		}
		SPFeatureScope scope = sPFeatureDefinition.Scope;
		if (SPFeatureScope.Web != scope && SPFeatureScope.Site != scope)
		{
			throw new SPException(SPResource.GetString("OnlySiteAndWebScopedFeaturesSupported"));
		}
		return scope;
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId)
	{
		return QueryFeatures(featureId, -1L);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	/// <param name="featureVersion"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId, Version featureVersion)
	{
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active, featureVersion);
		IEnumerator<SPFeature> enumerator = new SPContentDatabaseFeatureEnumerator(state, this, -1L);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	/// <param name="needsUpgrade"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId, bool needsUpgrade)
	{
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active, needsUpgrade);
		IEnumerator<SPFeature> enumerator = new SPContentDatabaseFeatureEnumerator(state, this, -1L);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="scope"></param>
	/// <param name="needsUpgrade"></param>
	public SPFeatureQueryResultCollection QueryFeatures(SPFeatureScope scope, bool needsUpgrade)
	{
		if (SPFeatureScope.Web != scope && SPFeatureScope.Site != scope)
		{
			throw new SPException(SPResource.GetString("OnlySiteAndWebScopedFeaturesSupported"));
		}
		GetFeaturesState state = new GetFeaturesState(scope, SPSolutionLevel.Active, needsUpgrade);
		IEnumerator<SPFeature> enumerator = new SPContentDatabaseFeatureEnumerator(state, this, -1L);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId, long pageNumber)
	{
		if (pageNumber != -1)
		{
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.QueryFeaturesPagingSupport))
			{
				ULS.SendTraceTag(7455169u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "QueryFeatures Paging Support is not flighted. PageNumber {0} -> {1}.", pageNumber, -1);
				pageNumber = -1L;
			}
			else
			{
				ULS.SendTraceTag(7455170u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "QueryFeatures Paging Support active with PageNumber {0}", pageNumber);
			}
		}
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active);
		IEnumerator<SPFeature> enumerator = new SPContentDatabaseFeatureEnumerator(state, this, pageNumber);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	private void FixPreconfiguredDatabasePermissions()
	{
		string initialCatalog = base.ConnectionString.InitialCatalog;
		StringBuilder stringBuilder = new StringBuilder();
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		string name = current.Name;
		ULS.SendTraceTag(3518557u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Changing dbo of {0} to {1}", initialCatalog, name);
		stringBuilder.AppendFormat("\nALTER AUTHORIZATION ON DATABASE::{0} TO {1}\n", SqlSession.QuoteIdentifier(initialCatalog), SqlSession.QuoteIdentifier(name));
		ULS.SendTraceTag(3437336u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Locking down access to database {0}", initialCatalog);
		stringBuilder.Append("\nEXEC sp_droprolemember N'db_owner', N'guest'\n");
		using (SqlCommand sqlCommand = new SqlCommand(stringBuilder.ToString()))
		{
			sqlCommand.CommandTimeout = 0;
			sqlCommand.CommandType = CommandType.Text;
			base.SqlSession.ExecuteNonQuery(sqlCommand);
		}
		ULS.SendTraceTag(3224840u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Giving database {0} to the farm account", initialCatalog);
		SPDatabase.FarmAccountTakeOwnership(this);
		ValidateLockedDownPreconfiguredDatabase();
		ValidateRoleMemberships();
	}

	private void ValidateLockedDownPreconfiguredDatabase()
	{
		ULS.SendTraceTag(3437337u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Look up list of DB owners");
		string cmdText = "SELECT m.name FROM sys.database_role_members AS i \r\nJOIN sys.database_principals AS n ON i.role_principal_id = n.principal_id\r\nJOIN sys.database_principals AS m ON i.member_principal_id = m.principal_id\r\nWHERE n.name = 'db_owner'";
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.CommandTimeout = 0;
		sqlCommand.CommandType = CommandType.Text;
		using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand);
		while (sqlDataReader.Read())
		{
			string text = sqlDataReader.GetString(0);
			ULS.SendTraceTag(3437338u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Found owner {0}", text);
			if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, "guest"))
			{
				ULS.SendTraceTag(3437339u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "{0} is not a valid owner", text);
				throw new InvalidOperationException(SPResource.GetString("AccessDenied"));
			}
		}
	}

	private void ValidateRoleMemberships()
	{
		SecurityIdentifier adminAppPoolSID = SPDatabase.GetAdminAppPoolSID(this);
		string text = adminAppPoolSID.ToString();
		ULS.SendTraceTag(3518558u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Found admin SID {0}", text);
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		string text2 = current.User.ToString();
		ULS.SendTraceTag(3518559u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Current user SID {0}", text2);
		ULS.SendTraceTag(3518560u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Look up role memberships");
		string cmdText = "SELECT n.name, m.sid FROM sys.database_role_members AS i \r\nJOIN sys.database_principals AS n ON i.role_principal_id = n.principal_id\r\nJOIN sys.database_principals AS m ON i.member_principal_id = m.principal_id";
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.CommandTimeout = 0;
		sqlCommand.CommandType = CommandType.Text;
		using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sqlCommand);
		while (sqlDataReader.Read())
		{
			string text3 = sqlDataReader.GetString(0);
			SqlBinary sqlBinary = sqlDataReader.GetSqlBinary(1);
			string text4 = SqlBinaryToSidString(sqlBinary);
			if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings("1", text4))
			{
				ULS.SendTraceTag(3518561u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "sa {0} allowed in role {1}", text4, text3);
			}
			else if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, text4))
			{
				ULS.SendTraceTag(3518562u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Admin {0} allowed in role {1}", text4, text3);
			}
			else if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text2, text4))
			{
				ULS.SendTraceTag(3518563u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Current user {0} allowed in role {1}", text4, text3);
			}
			else
			{
				ULS.SendTraceTag(3518592u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable, "Unexpected member {0} found in role {1}. Review this with your SQL and Group Policy admins.", text4, text3);
			}
		}
	}

	private string SqlBinaryToSidString(SqlBinary sqlBin)
	{
		byte[] value = sqlBin.Value;
		string text = "";
		try
		{
			SecurityIdentifier securityIdentifier = new SecurityIdentifier(value, 0);
			text = securityIdentifier.ToString();
		}
		catch (ArgumentOutOfRangeException)
		{
			for (int i = 0; i < sqlBin.Length; i++)
			{
				if (!string.IsNullOrEmpty(text))
				{
					text += " ";
				}
				text += sqlBin[i];
			}
			ULS.SendTraceTag(3518593u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Found non-standard SQL SID. Translated to raw data {0}", text);
		}
		return text;
	}

	public static void CreateFromPreconfiguredDatabase(SqlConnectionStringBuilder connBuilder, string strDatabaseName)
	{
		string strPrebakedPath = Microsoft.SharePoint.Utilities.SPUtility.GetTemplatesSetupPath() + "\\SQL\\EmptyContentDB.bak";
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		string name = current.Name;
		ULS.SendTraceTag(3224844u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Replacing placeholder UserName in Versions table with {0}", name);
		name = SqlSession.QuoteString(name);
		string strPostRestoreAction = "\r\nUPDATE " + SqlSession.QuoteIdentifier(strDatabaseName) + ".[dbo].[Versions] SET UserName='" + name + "'";
		SPDatabase.CreateFromFilePath(connBuilder, strDatabaseName, strPrebakedPath, fCreateNewShare: true, strPostRestoreAction);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />.</returns>
	/// <param name="connection"></param>
	public static SPContentDatabase CreateUnattachedContentDatabase(SqlConnectionStringBuilder connection)
	{
		if (connection == null)
		{
			throw new ArgumentNullException("connection");
		}
		return CreateUnattachedContentDatabase(connection.DataSource, connection.InitialCatalog, connection.UserID, connection.Password);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />.</returns>
	/// <param name="databaseInstanceServer"></param>
	/// <param name="databaseName"></param>
	/// <param name="username"></param>
	/// <param name="password"></param>
	public static SPContentDatabase CreateUnattachedContentDatabase(string databaseInstanceServer, string databaseName, string username, string password)
	{
		SPSqlConnectionString.SplitServerAndInstance(databaseInstanceServer, out var server, out var instance);
		SafeSqlConnectionStringBuilder safeSqlConnectionStringBuilder = new SafeSqlConnectionStringBuilder();
		safeSqlConnectionStringBuilder.DataSource = SPSqlConnectionString.GetNormalizedDataSource(server, instance);
		safeSqlConnectionStringBuilder.InitialCatalog = databaseName;
		safeSqlConnectionStringBuilder.Enlist = false;
		if (string.IsNullOrEmpty(username))
		{
			safeSqlConnectionStringBuilder.IntegratedSecurity = true;
		}
		else
		{
			safeSqlConnectionStringBuilder.IntegratedSecurity = false;
			safeSqlConnectionStringBuilder.UserID = username;
			safeSqlConnectionStringBuilder.Password = ((password == null) ? string.Empty : password);
		}
		SPFarm local = SPFarm.Local;
		SPServer sPServer = new SPServer(server, local, Guid.NewGuid());
		SPFarm.Local.Servers.Ensure(sPServer);
		bool existsInFarm = false;
		SPDatabaseServiceInstance sPDatabaseServiceInstance = sPServer.ServiceInstances.GetValue<SPDatabaseServiceInstance>(instance);
		if (sPDatabaseServiceInstance == null)
		{
			sPDatabaseServiceInstance = new SPDatabaseServiceInstance(instance, sPServer, local.Services.GetValue<SPDatabaseService>());
			if (!string.IsNullOrEmpty(username))
			{
				sPDatabaseServiceInstance.AuthMode = SPDatabaseServiceInstanceAuth.SqlAuth;
			}
			sPServer.ServiceInstances.Ensure(sPDatabaseServiceInstance);
		}
		else
		{
			foreach (SPDatabase database in sPDatabaseServiceInstance.Databases)
			{
				if (database is SPContentDatabase && database.Name == databaseName)
				{
					existsInFarm = true;
				}
			}
		}
		SPWebApplication local2 = SPAdministrationWebApplication.Local;
		ULS.SendTraceTag(1633773362u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Connecting to unattached content database. Connection string acquired: {0}. On Thread {1}.", SqlSession.GetConnectionStringForLogging(safeSqlConnectionStringBuilder.ToString()), Thread.CurrentThread.ManagedThreadId);
		SPContentDatabase sPContentDatabase = new SPContentDatabase(sPDatabaseServiceInstance, databaseName, username, password, 10000, 10000, SPObjectStatus.Online);
		sPContentDatabase.ConnectionString = safeSqlConnectionStringBuilder;
		sPContentDatabase.m_WebApplication = local2;
		sPContentDatabase.m_ExistsInFarm = existsInFarm;
		sPContentDatabase.m_IsAttachedToFarm = false;
		sPContentDatabase.Invalidate();
		sPContentDatabase.ValidateBackwardsCompatibility();
		sPContentDatabase.SetUnattachedDatabase(isUI: false);
		sPContentDatabase.PromoteProperties();
		return sPContentDatabase;
	}

	internal void SetUnattachedDatabase(bool isUI)
	{
		Guid id = base.Id;
		Hashtable hashtable = SPThreadContext.Get("unattachedDatabases") as Hashtable;
		if (hashtable == null)
		{
			hashtable = new Hashtable();
			SPThreadContext.Set("unattachedDatabases", hashtable);
		}
		if (hashtable != null && !hashtable.ContainsKey(id))
		{
			hashtable.Add(id, this);
			if (isUI)
			{
				SPThreadContext.Items["UnattachedUI"] = "true";
			}
			else
			{
				SPThreadContext.Items["UnattachedDatabase"] = "true";
			}
		}
	}

	internal void RemoveUnattachedDatabase(bool isUI)
	{
		Hashtable hashtable = SPThreadContext.Get("unattachedDatabases") as Hashtable;
		Guid id = base.Id;
		if (hashtable == null)
		{
			throw new InvalidOperationException();
		}
		if (hashtable.ContainsKey(id))
		{
			hashtable.Remove(id);
			if (hashtable.Count == 0)
			{
				if (isUI)
				{
					SPThreadContext.Items["UnattachedUI"] = "false";
				}
				else
				{
					SPThreadContext.Items["UnattachedDatabase"] = "false";
				}
			}
			return;
		}
		throw new InvalidOperationException();
	}

	internal void UpdateAlternateAccessMapping(SPAlternateUrlCollection collection)
	{
		try
		{
			if (AlternateAccessMappingXml == null || collection.HasMissingUrl(AlternateAccessMappingXml))
			{
				DirtyDocumentWithForwardLinks();
			}
		}
		catch (Exception)
		{
		}
		AlternateAccessMappingXml = collection.Xml;
	}

	internal void DirtyDocumentWithForwardLinks()
	{
		ULS.SendTraceTag(1652044914u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "All documents with forward links in content database [{0}] is being dirtied.", new object[1] { this }));
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DirtyDocWithForwardLinks();
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number != 3906)
			{
				throw;
			}
		}
	}

	internal HashSet<Guid> GetSiteNeedsFeatureUpgrade()
	{
		Dictionary<Guid, bool> dictSitesNeedUpgrade = null;
		Dictionary<Guid, bool> dictSitesNeedFeatureUpgrade = null;
		SPContentDatabaseSequence.GetSiteNeedsUpgrade(SPManager.Instance.Session, this, out dictSitesNeedUpgrade, out dictSitesNeedFeatureUpgrade);
		HashSet<Guid> hashSet = new HashSet<Guid>();
		foreach (KeyValuePair<Guid, bool> item in dictSitesNeedUpgrade)
		{
			hashSet.Add(item.Key);
		}
		foreach (KeyValuePair<Guid, bool> item2 in dictSitesNeedFeatureUpgrade)
		{
			hashSet.Add(item2.Key);
		}
		return hashSet;
	}

	internal void GetAppSiteDomainPrefix(Guid siteId, out string subscriptionName, out string appSiteDomainId)
	{
		SqlParameter SubscriptionName = null;
		SqlParameter AppSiteDomainId = null;
		subscriptionName = null;
		appSiteDomainId = null;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetAppSiteDomainPrefix(siteId, out SubscriptionName, out AppSiteDomainId);
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		switch (sPSqlCommand.ReturnValue)
		{
		case 2:
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(2461981u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteWithIdCouldNotBeFound", siteId.ToString());
			break;
		default:
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_GetAppSiteDomainPrefix", sPSqlCommand.ReturnValue));
		case 0:
			break;
		}
		if (SubscriptionName != null && DBNull.Value != SubscriptionName.Value)
		{
			subscriptionName = (string)SubscriptionName.Value;
		}
		if (AppSiteDomainId != null && DBNull.Value != AppSiteDomainId.Value)
		{
			appSiteDomainId = (string)AppSiteDomainId.Value;
		}
	}

	internal void GetSiteUrls(Guid siteId, out List<SPSiteUrl> siteUrls)
	{
		siteUrls = null;
		SqlParameter SiteUrls = null;
		SqlParameter FullUrl = null;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteUrls(siteId, out FullUrl, out SiteUrls);
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		switch (sPSqlCommand.ReturnValue)
		{
		case 2:
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(2461982u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteWithIdCouldNotBeFound", siteId.ToString());
			break;
		default:
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_GetSiteUrls", sPSqlCommand.ReturnValue));
		case 0:
			break;
		}
		if (SiteUrls == null || DBNull.Value == SiteUrls.Value)
		{
			return;
		}
		string text = (string)SiteUrls.Value;
		if (!string.IsNullOrEmpty(text))
		{
			string path = null;
			if (FullUrl != null && DBNull.Value != FullUrl.Value)
			{
				path = (string)FullUrl.Value;
			}
			siteUrls = SiteUrlsStr2Lst(text, path);
		}
	}

	internal void SetAppSiteDomainPrefix(Guid siteId, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls)
	{
		if (string.IsNullOrEmpty(subscriptionName))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461983u, ULSCat.msoulscat_WSS_AppDeployment, "subscriptionName", typeof(ArgumentNullException));
		}
		if (string.IsNullOrEmpty(appSiteDomainId))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461984u, ULSCat.msoulscat_WSS_AppDeployment, "appSiteDomainId", typeof(ArgumentNullException));
		}
		ULS.SendTraceTag(2461985u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to set app site domain prefix in content db. Site Id {0}. SubscriptionName is {1}. AppSiteDomaindId is {2}.", siteId, subscriptionName, appSiteDomainId);
		if (string.IsNullOrEmpty(appSiteDomainId))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461986u, ULSCat.msoulscat_WSS_AppDeployment, "appSiteDomainId", typeof(ArgumentNullException));
		}
		SPStoredProceduresContent.tvpSiteUrls2 SiteUrls;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetAppSiteDomainPrefixInContentDb(siteId, subscriptionName, appSiteDomainId, out SiteUrls))
		{
			SiteUrlsToTvpSiteUrls2(siteUrls, ref SiteUrls);
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
			switch (sPSqlCommand.ReturnValue)
			{
			case 2:
				Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(2461987u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteWithIdCouldNotBeFound", siteId);
				break;
			default:
				ULS.SendTraceTag(2462016u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Unexpected, "Invalid return code {0} from store proc proc_SetAppSiteDomainPrefixInContentDb", sPSqlCommand.ReturnValue);
				throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_SetAppSiteDomainPrefixInContentDb", sPSqlCommand.ReturnValue));
			case 0:
				break;
			}
		}
		ULS.SendTraceTag(2462017u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Set app site domain prefix in content db. Site Id {0}. SubscriptionName is {1}. AppSiteDomaindId is {2}.", siteId, subscriptionName, appSiteDomainId);
	}

	internal static void SiteUrlsToTvpSiteUrls2(List<SPSiteUrl> siteUrls, ref SPStoredProceduresContent.tvpSiteUrls2 tvpSiteUrls)
	{
		if (siteUrls == null || siteUrls.Count == 0)
		{
			return;
		}
		foreach (SPSiteUrl siteUrl in siteUrls)
		{
			Uri url = siteUrl.Url;
			tvpSiteUrls.Add(SPHttpUtility.UrlPathDecode(url.Authority, allowHashParameter: false), url.Scheme, (byte)siteUrl.Zone, siteUrl.AppSiteDomainId);
		}
	}

	protected internal override void CleanupAfterMount()
	{
		CleanupAfterMount("dbo");
	}

	internal override void CleanupAfterMount(string schemaName)
	{
		base.CleanupAfterMount(schemaName);
		ConcurrentSiteUpgradeSessionLimit = 10u;
	}

	internal bool IsPostRegisterFixupFlagSet(SPContentDatabasePostRegisterFixupFlag flag)
	{
		return 0 != ((uint)PostRegisterFixupFlags & (uint)flag);
	}

	internal void SetPostRegisterFixupFlag(SPContentDatabasePostRegisterFixupFlag flag)
	{
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			PostRegisterFixupFlags |= (int)flag;
		}
	}

	internal void ClearPostRegisterFixupFlag(SPContentDatabasePostRegisterFixupFlag flag)
	{
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			PostRegisterFixupFlags &= (int)(~flag);
		}
	}

	internal bool AcquireUnsafeHighActivityLock(string activityName)
	{
		try
		{
			string databaseInformation = GetDatabaseInformation("HighActivityLock");
			if (databaseInformation != null)
			{
				string[] array = databaseInformation.Split(',');
				if (array.Length != 4)
				{
					ULS.SendTraceTag(5326921u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Invalid HighActivityLock format for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
				}
				else
				{
					DateTime result = DateTime.MinValue;
					if (!DateTime.TryParse(array[1], CultureInfo.InvariantCulture, DateTimeStyles.None, out result))
					{
						ULS.SendTraceTag(5326922u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Invalid HighActivityLock date format for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
					}
					else
					{
						if (!(DateTime.UtcNow.Subtract(result).TotalHours > 24.0))
						{
							ULS.SendTraceTag(5326924u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HighActivityLock currently locked for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
							return false;
						}
						ULS.SendTraceTag(5326923u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HighActivityLock expired for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
					}
				}
			}
			databaseInformation = $"{activityName},{DateTime.UtcNow.ToString(CultureInfo.InvariantCulture)},{Environment.MachineName},{Process.GetCurrentProcess().Id}";
			SetDatabaseInformation("HighActivityLock", databaseInformation);
			string databaseInformation2 = GetDatabaseInformation("HighActivityLock");
			if (databaseInformation2 == databaseInformation)
			{
				ULS.SendTraceTag(5326925u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HighActivityLock successfully locked for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
				return true;
			}
			ULS.SendTraceTag(5326926u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "HighActivityLock lock failed due to another lock for ContentDB [{0}]: expected [{1}], found [{2}]", base.Name, databaseInformation, databaseInformation2);
			return false;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5326927u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Exception inside HighActivityLock.AcquireUnsafeHighActivityLock for ContentDB [{0}]: [{1}]", base.Name, ex.ToString());
		}
		return true;
	}

	internal void ReleaseUnsafeHighActivityLock(string activityName)
	{
		try
		{
			string databaseInformation = GetDatabaseInformation("HighActivityLock");
			if (databaseInformation != null)
			{
				string[] array = databaseInformation.Split(',');
				if (array.Length != 4)
				{
					ULS.SendTraceTag(5326928u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Invalid HighActivityLock format for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
				}
				else if (array[0] != activityName)
				{
					ULS.SendTraceTag(5326929u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "HighActivityLock name mismatch for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
				}
				else
				{
					SetDatabaseInformation("HighActivityLock", null);
					ULS.SendTraceTag(5326930u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HighActivityLock successfully unlocked for ContentDB [{0}]: [{1}]", base.Name, databaseInformation);
				}
			}
			else
			{
				ULS.SendTraceTag(5326931u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "HighActivityLock does not exist even though expected for ContentDB [{0}]", base.Name);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5326932u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Exception inside HighActivityLock.ReleaseUnsafeHighActivityLock for ContentDB [{0}]: [{1}]", base.Name, ex.ToString());
		}
	}

	protected override bool PreventConnectionDuringUpgrade()
	{
		bool result = false;
		if (base.Status == SPObjectStatus.Upgrading && !InUpgradeSession)
		{
			string applicationPoolUserName = ApplicationPoolUserName;
			string processUserName = ProcessUserName;
			result = !string.Equals(processUserName, applicationPoolUserName, StringComparison.OrdinalIgnoreCase) && SPSecurity.AdministrationAllowedInCurrentProcess && string.Equals(processUserName, SPFarm.Local.TimerService.ProcessIdentity.Username, StringComparison.OrdinalIgnoreCase) && !SPSecurity.RunningInSecurityTokenServiceContext;
		}
		return result;
	}

	private void EnsureAttachedToFarm()
	{
		if (!IsAttachedToFarm)
		{
			string text = UpgradeContext["AllowUnattached"];
			if (text == null || 0 != string.Compare(text, "true", StringComparison.OrdinalIgnoreCase))
			{
				throw new NotSupportedException();
			}
			ULS.SendTraceTag(4760387u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Allow unattached content db because of the UpgradeContext[AllowUnattached] is true");
		}
	}

	internal virtual void ValidateAsMigrationTarget(ServiceExtensionType serviceType, Guid partitionId, SPDatabaseMigrationOptions migrationOptions, ref bool isSubscription)
	{
		ULS.SendTraceTag(5309514u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Validating content database '{0}' for migration of partition ID '{1}' and service type '{2}'.", DisplayName, partitionId, serviceType);
		try
		{
			if (base.Status != SPObjectStatus.Online)
			{
				throw new InvalidOperationException(SPResource.GetString("ContentDatabaseNotOnline", DisplayName, base.Status));
			}
			if (IsReadOnly)
			{
				throw new InvalidOperationException(SPResource.GetString("ContentDatabaseCannotBeUsedForMigration", DisplayName, "IsReadOnly"));
			}
			isSubscription = SiteSubscriptions[partitionId] != null;
			if (!isSubscription)
			{
				if (!SiteExists(partitionId, false))
				{
					throw new InvalidOperationException(SPResource.GetString("SiteCollectionNotFoundInDestinationDatabase", partitionId, DisplayName));
				}
			}
			else if ((migrationOptions & SPDatabaseMigrationOptions.Overwrite) == 0 && SPServiceDataMap.GetServiceDataSubscription(serviceType, this).Contains(partitionId))
			{
				throw new InvalidOperationException(SPResource.GetString("SiteSubscriptionDuplicateSubscriptionMapping", base.Id, serviceType));
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(5309515u, ULSCat.msoulscat_WSS_Database, ex, "Could not validate content database '{0}' for migration of partition ID '{1}' and service type '{2}'.", DisplayName, partitionId, serviceType);
			throw;
		}
	}

	internal void RemoveOneSubscriptionMap(Guid siteSubscriptionId)
	{
		using SPSqlCommand sPSqlCommand = new SPSqlCommand();
		sPSqlCommand.Parameters.AddWithValue("@SiteSubscriptionId", siteSubscriptionId);
		foreach (SPContentDatabaseExtension item in (IEnumerable<SPContentDatabaseExtension>)DatabaseExtensions)
		{
			if (!string.IsNullOrEmpty(item.SiteSubscriptionDeletionStoredProcedureName))
			{
				try
				{
					string query = string.Format(CultureInfo.InvariantCulture, "EXEC {0} @SiteSubscriptionId;", new object[1] { item.SiteSubscriptionDeletionStoredProcedureName });
					sPSqlCommand.SetQuery(query);
					sPSqlCommand.CommandTimeout = 0;
					base.SqlSession.ExecuteNonQuery(sPSqlCommand);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5611737u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error executing [{0}] on content database extention[{1}:{2}:{3}] : {4}", item.SiteSubscriptionDeletionStoredProcedureName, ToString(), siteSubscriptionId, item.ToString(), ex.ToString());
				}
			}
		}
	}

	private bool HasFundementalSite(Guid subscriptionId)
	{
		ULS.SendTraceTag(7984709u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HasFundementalSite called on subscription {0}", subscriptionId);
		ISPSiteLookupProviderExtensionMap iSPSiteLookupProviderExtensionMap = base.ConfigurationDatabase.SiteLookupProvider as ISPSiteLookupProviderExtensionMap;
		Guid defaultExtensionDataHost = iSPSiteLookupProviderExtensionMap.GetDefaultExtensionDataHost(subscriptionId);
		ULS.SendTraceTag(7984710u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "HasFundementalSite found funsite database {0} for subscription {1}", defaultExtensionDataHost, subscriptionId);
		return defaultExtensionDataHost == base.Id;
	}

	public void RemoveSubscriptionMaps(Guid[] sourceSiteSubscriptionIds, Guid[] targetSiteSubscriptionIds, bool isMitosisSource, bool isExtraLargeTenant)
	{
		Guid[] array = (isMitosisSource ? targetSiteSubscriptionIds : sourceSiteSubscriptionIds);
		Guid guid = targetSiteSubscriptionIds[0];
		ULS.SendTraceTag(5611734u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Remove [{0}] subscription maps from db [{1}]. IsMitosisSource [{2}]. IsExtraLargeTenant [{3}].", array.Length, DisplayName, isMitosisSource, isExtraLargeTenant);
		if (isExtraLargeTenant && targetSiteSubscriptionIds.Length > 1)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Dedicated content database must belong to one and only one subscription id. {0}", new object[1] { targetSiteSubscriptionIds.Length }));
		}
		if (isExtraLargeTenant && isMitosisSource)
		{
			ULS.SendTraceTag(7984711u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Processing extra large subscription {0} as the mitosis source.", guid);
			if (!HasFundementalSite(guid))
			{
				ULS.SendTraceTag(7984712u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Extra Large Tenant [{0}] is splitting from db [{1}]. Removing service DSN from it since it does not contain the fundemental site.", guid, DisplayName);
				RemoveOneSubscriptionMap(guid);
				SPServiceDataMap.ResetServiceDataDsn(guid, ServiceExtensionType.All, this);
			}
			return;
		}
		Guid[] array2 = array;
		foreach (Guid siteSubscriptionId in array2)
		{
			RemoveOneSubscriptionMap(siteSubscriptionId);
			SPServiceDataMap.ResetServiceDataDsn(siteSubscriptionId, ServiceExtensionType.All, this);
		}
		if (isExtraLargeTenant && !isMitosisSource)
		{
			ULS.SendTraceTag(7984713u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Processing extra large subscription {0} as the mitosis target.", guid);
			if (!HasFundementalSite(guid))
			{
				ULS.SendTraceTag(7984714u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Extra Large Tenant [{0}] is splitting to db [{1}]. Removing service DSN from it since it does not contain the fundemental site.", guid, DisplayName);
				RemoveOneSubscriptionMap(guid);
				SPServiceDataMap.ResetServiceDataDsn(guid, ServiceExtensionType.All, this);
			}
		}
		if (!isMitosisSource)
		{
			RestoreExtensionMap();
		}
	}

	internal void ShrinkDrainedDB()
	{
		if (DrainingToAbsTimerJobEnabled)
		{
			SPWebApplication webApplication = WebApplication;
			ShrinkDBInternal((webApplication != null) ? webApplication.MaxAutoShrinkTargetSizeMB : 102400, (webApplication != null) ? webApplication.MinAutoShrinkDBFreeSizeMB : 25600, 2048);
		}
	}

	public void ShrinkDB(int shrinkDeltaMB, int iterationCount)
	{
		if (!AcquireUnsafeHighActivityLock("SPContentDatabase.ShrinkDB"))
		{
			ULS.SendTraceTag(7373700u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Skipping shrink of the database because it was unable to acquire HighActivityLock.", base.Name);
			return;
		}
		try
		{
			ShrinkDBInternal(int.MaxValue, 0, shrinkDeltaMB, iterationCount);
		}
		finally
		{
			ReleaseUnsafeHighActivityLock("SPContentDatabase.ShrinkDB");
		}
	}

	internal void ShrinkDBInternal(int maxTargetSizeMB = int.MaxValue, int minDBFreeSizeMB = 51200, int shrinkDeltaMB = 10000, int iterationCount = 50)
	{
		if (base.IsSqlAzure)
		{
			return;
		}
		try
		{
			string cmdText = string.Format("\r\n                    DECLARE @DBSizeMB int\r\n                    DECLARE @DBFreeSize int\r\n                    DECLARE @DBTargetSizeMB int \r\n                    DECLARE @MaxShrinkSizeMB int        \r\n                    SET @MaxShrinkSizeMB = {0}\r\n                    DECLARE @Shrinkcount int \r\n                    SET @Shrinkcount = 0\r\n                    \r\n                    SELECT \r\n                        @DBSizeMB =   convert(decimal(12,2),round(datafile.size/128.000,2)) ,\r\n                        @DBTargetSizeMB = convert(decimal(12,2),round(fileproperty(datafile.name,'SpaceUsed')/128.000,2)),\r\n                        @DBFreeSize =convert(decimal(12,2),round((datafile.size-fileproperty(datafile.name,'SpaceUsed'))/128.000,2)) \r\n                    FROM  dbo.sysfiles as datafile\r\n                    WHERE fileid = 1\r\n                    \r\n                    IF (@DBFreeSize > {2} AND @DBTargetSizeMB < {3})\r\n                    BEGIN\r\n                        \r\n                        SET @DBFreeSize = @MaxShrinkSizeMB + 1\r\n                        WHILE (@DBFreeSize  IS NOT NULL AND @DBFreeSize > @MaxShrinkSizeMB  AND @Shrinkcount < {1})\r\n                        BEGIN            \r\n                            SELECT \r\n                                @DBSizeMB =   convert(decimal(12,2),round(datafile.size/128.000,2)) ,\r\n                                @DBTargetSizeMB = convert(decimal(12,2),round(fileproperty(datafile.name,'SpaceUsed')/128.000,2)),\r\n                                @DBFreeSize =convert(decimal(12,2),round((datafile.size-fileproperty(datafile.name,'SpaceUsed'))/128.000,2)) \r\n                            FROM  dbo.sysfiles as datafile\r\n                            WHERE fileid = 1\r\n                            \r\n                            IF (@DBFreeSize  IS NOT NULL AND @DBFreeSize > @MaxShrinkSizeMB)\r\n                            BEGIN\r\n                                SET @DBTargetSizeMB = @DBSizeMB - @MaxShrinkSizeMB\r\n                            END\r\n                            IF (@DBTargetSizeMB IS NULL OR @DBTargetSizeMB < 10000)\r\n                            BEGIN\r\n                                SET @DBTargetSizeMB = 10000\r\n                            END\r\n                            SET @Shrinkcount = @Shrinkcount + 1\r\n                            DBCC SHRINKFILE(1, @DBTargetSizeMB)\r\n                        END\r\n                    END \r\n                    ", shrinkDeltaMB, iterationCount, minDBFreeSizeMB, maxTargetSizeMB);
			using SqlCommand sqlCommand = new SqlCommand(cmdText);
			sqlCommand.CommandType = CommandType.Text;
			base.SqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6094997u, ULSCat.msoulscat_WSS_Health, ex, "An error occured while shrink  the database, {0}, for shrink ", base.Name, ex.ToString());
			throw ex;
		}
	}
}
