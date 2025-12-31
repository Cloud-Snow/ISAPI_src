using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Configuration;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using System.Web;
using Microsoft.Office.Server.ActivityFeed;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.ObjectCache;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[BackupBehavior]
[Guid("369D67FE-7817-4f05-A34B-8AF92E3BB929")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SupportedServiceApplication("E12223EB-F793-4e73-9F5B-3BFCC06ED092", "1.0.0.0", typeof(Microsoft.Office.Server.Administration.UserProfileServiceProxy))]
internal sealed class UserProfileApplicationProxy : SPIisWebServiceApplicationProxy
{
	public enum UPAConnectionMode
	{
		Auto,
		Local,
		CrossFarm,
		CrossGeo
	}

	internal sealed class DataCache
	{
		private const string c_ManagedPropertyMappingCacheName = "ManagedPropertyMappings";

		private Guid m_UserProfileApplicationProxyId;

		private Guid m_partitionID;

		private string m_SerializedUserAcl;

		private SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> m_UserAcl = new SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>();

		private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy
		{
			get
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies[m_UserProfileApplicationProxyId];
				if (userProfileApplicationProxy != null)
				{
					return userProfileApplicationProxy;
				}
				throw new InvalidOperationException();
			}
		}

		internal ProfilePropertyManager ProfilePropertyManager
		{
			get
			{
				ProfilePropertyManager profilePropertyManager = GetCachedData<ProfilePropertyManager>();
				if (profilePropertyManager == null)
				{
					profilePropertyManager = ProfilePropertyManager.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(profilePropertyManager);
				}
				return profilePropertyManager;
			}
		}

		internal ProfileSubtypeManager ProfileSubtypeManager
		{
			get
			{
				ProfileSubtypeManager profileSubtypeManager = GetCachedData<ProfileSubtypeManager>();
				if (profileSubtypeManager == null)
				{
					profileSubtypeManager = ProfileSubtypeManager.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(profileSubtypeManager);
				}
				return profileSubtypeManager;
			}
		}

		internal PropertyDataTypeCollection PropertyDataTypeCollection
		{
			get
			{
				PropertyDataTypeCollection propertyDataTypeCollection = GetCachedData<PropertyDataTypeCollection>();
				if (propertyDataTypeCollection == null)
				{
					propertyDataTypeCollection = PropertyDataTypeCollection.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(propertyDataTypeCollection);
				}
				return propertyDataTypeCollection;
			}
		}

		internal PrivacyPolicyManager PrivacyPolicyManager
		{
			get
			{
				PrivacyPolicyManager privacyPolicyManager = GetCachedData<PrivacyPolicyManager>();
				if (privacyPolicyManager == null)
				{
					privacyPolicyManager = PrivacyPolicyManager.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(privacyPolicyManager);
				}
				return privacyPolicyManager;
			}
		}

		internal Microsoft.Office.Server.UserProfiles.ProfileMasterCache ProfileMasterCache
		{
			get
			{
				Microsoft.Office.Server.UserProfiles.ProfileMasterCache profileMasterCache = GetCachedData<Microsoft.Office.Server.UserProfiles.ProfileMasterCache>();
				if (profileMasterCache == null)
				{
					profileMasterCache = Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(profileMasterCache);
				}
				return profileMasterCache;
			}
		}

		internal ActivityManager ActivityManager
		{
			get
			{
				ActivityManager activityManager = GetCachedData<ActivityManager>();
				if (activityManager == null)
				{
					activityManager = ActivityManager.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(activityManager);
				}
				return activityManager;
			}
		}

		internal Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings PluggableSocialSecurityTrimmerSettings
		{
			get
			{
				Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = GetCachedData<Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings>();
				if (pluggableSocialSecurityTrimmerSettings == null)
				{
					pluggableSocialSecurityTrimmerSettings = Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings.GetSettings(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(pluggableSocialSecurityTrimmerSettings);
				}
				return pluggableSocialSecurityTrimmerSettings;
			}
		}

		internal GlobalPersonalSitesListSyncedListLoader GlobalPersonalSitesListSyncedListLoader
		{
			get
			{
				GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GetCachedData<GlobalPersonalSitesListSyncedListLoader>();
				if (globalPersonalSitesListSyncedListLoader == null)
				{
					globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(globalPersonalSitesListSyncedListLoader);
				}
				return globalPersonalSitesListSyncedListLoader;
			}
		}

		internal Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader GlobalHybridPersonalSiteSyncedListLoader
		{
			get
			{
				if (ServerApplication.IsSPO)
				{
					return null;
				}
				Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader globalHybridPersonalSiteSyncedListLoader = GetCachedData<Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader>();
				if (globalHybridPersonalSiteSyncedListLoader == null)
				{
					globalHybridPersonalSiteSyncedListLoader = Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(globalHybridPersonalSiteSyncedListLoader);
				}
				return globalHybridPersonalSiteSyncedListLoader;
			}
		}

		internal PersonalizationLinksSyncedListLoader PersonalizationLinksSyncedListLoader
		{
			get
			{
				PersonalizationLinksSyncedListLoader personalizationLinksSyncedListLoader = GetCachedData<PersonalizationLinksSyncedListLoader>();
				if (personalizationLinksSyncedListLoader == null)
				{
					personalizationLinksSyncedListLoader = PersonalizationLinksSyncedListLoader.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(personalizationLinksSyncedListLoader);
				}
				return personalizationLinksSyncedListLoader;
			}
		}

		internal PublishedLinksSyncedListLoader PublishedLinksSyncedListLoader
		{
			get
			{
				PublishedLinksSyncedListLoader publishedLinksSyncedListLoader = GetCachedData<PublishedLinksSyncedListLoader>();
				if (publishedLinksSyncedListLoader == null)
				{
					publishedLinksSyncedListLoader = PublishedLinksSyncedListLoader.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(publishedLinksSyncedListLoader);
				}
				return publishedLinksSyncedListLoader;
			}
		}

		internal Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration PersonalSiteConfiguration
		{
			get
			{
				Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = GetCachedData<Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration>();
				if (personalSiteConfiguration == null)
				{
					personalSiteConfiguration = Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration.GetInstanceForProxy(UserProfileApplicationProxy, m_partitionID);
					SetCachedData(personalSiteConfiguration);
				}
				return personalSiteConfiguration;
			}
		}

		internal bool HasManagedPropertyMappings => GetCachedData<Dictionary<string, string>>("ManagedPropertyMappings") != null;

		internal Microsoft.Office.Server.Administration.PartitionProperties PartitionProperties => UserProfileApplicationProxy.PartitionPropertiesCache.GetPartitionProperties(m_partitionID);

		internal SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> UserAcl
		{
			get
			{
				if (!string.Equals(m_SerializedUserAcl, PartitionProperties.SerializedUserAcl, StringComparison.Ordinal))
				{
					m_SerializedUserAcl = PartitionProperties.SerializedUserAcl;
					SPAclFormatter sPAclFormatter = new SPAclFormatter();
					m_UserAcl = sPAclFormatter.Deserialize<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>(m_SerializedUserAcl);
				}
				return m_UserAcl;
			}
		}

		internal DataCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		{
			m_UserProfileApplicationProxyId = userProfileApplicationProxy.Id;
			m_partitionID = partitionID;
		}

		private T GetCachedData<T>(string cacheName)
		{
			string objectTypeName = typeof(DataCache).ToString();
			string text = m_UserProfileApplicationProxyId.ToString() + m_partitionID.ToString();
			string id = cacheName + typeof(T).ToString() + text;
			return (T)SPCache.Cache.Get(objectTypeName, id);
		}

		private T GetCachedData<T>()
		{
			return GetCachedData<T>(string.Empty);
		}

		private void SetCachedData<T>(T data, string cacheName)
		{
			string objectTypeName = typeof(DataCache).ToString();
			string text = m_UserProfileApplicationProxyId.ToString() + m_partitionID.ToString();
			string text2 = cacheName + typeof(T).ToString() + text;
			TimeSpan expireAfter = new TimeSpan(0, Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.DataCacheObjectDuration, 0);
			SPCache.Cache.Put(objectTypeName, new SPCachedObject(text2, data, text, expireAfter));
			ULS.SendTraceTag(6350086u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DataCache.SetCachedData: Added type {0} for PartitionId {1} DataId {2}", typeof(T).Name, m_partitionID, text2);
		}

		private void SetCachedData<T>(T data)
		{
			SetCachedData(data, string.Empty);
		}

		private void ClearCachedData<T>(string cacheName)
		{
			string objectTypeName = typeof(DataCache).ToString();
			string text = m_UserProfileApplicationProxyId.ToString() + m_partitionID.ToString();
			string id = cacheName + typeof(T).ToString() + text;
			SPCache.Cache.Delete(objectTypeName, id, recursive: true);
		}

		private void ClearCachedData<T>()
		{
			ClearCachedData<T>(string.Empty);
		}

		internal void ClearPluggableSocialSecurityTrimmerSettingsCache()
		{
			ClearCachedData<Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings>();
		}

		internal void SetManagedPropertyMappings(Dictionary<string, string> managedPropertyMappings)
		{
			SetCachedData(managedPropertyMappings, "ManagedPropertyMappings");
		}

		internal string GetManagedPropertyMapping(string propertyName)
		{
			string value = null;
			GetCachedData<Dictionary<string, string>>("ManagedPropertyMappings")?.TryGetValue(propertyName, out value);
			return value;
		}

		internal bool CheckUserAccess(Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
		{
			bool flag = false;
			if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsUserAnonymous)
			{
				flag = UserAcl.DoesUserHavePermissions(rights);
				if (!flag)
				{
					flag = CheckAdminOverrideAccess(rights);
				}
			}
			return flag;
		}

		private bool CheckAdminOverrideAccess(Microsoft.Office.Server.Administration.UserProfileApplicationUserRights userRights)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights adminOverrideRights = Microsoft.Office.Server.Administration.UserProfileApplication.GetAdminOverrideRights(userRights);
			if (adminOverrideRights == Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None)
			{
				return false;
			}
			return UserProfileApplicationProxy.CheckAdministrationAccess(adminOverrideRights);
		}

		internal void DemandUserAccess(Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
		{
			if (!CheckUserAccess(rights))
			{
				throw new UnauthorizedAccessException();
			}
		}

		internal void SetUserAcl(SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl)
		{
			SetUserAcl(acl, enforceAccessCheck: true);
		}

		internal void SetUserAcl(SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl, bool enforceAccessCheck)
		{
			if (enforceAccessCheck)
			{
				UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManagePermissions);
			}
			SPAclFormatter sPAclFormatter = new SPAclFormatter();
			string serializedUserAcl = ((acl != null) ? sPAclFormatter.Serialize(acl) : null);
			PartitionProperties.SerializedUserAcl = serializedUserAcl;
		}

		internal void SetMySiteReaders(string readers)
		{
			UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManagePermissions);
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = PersonalSiteConfiguration;
			personalSiteConfiguration.CommitPersonalSiteSettings(PartitionProperties.CanonicalMySitePortalUrl, personalSiteConfiguration.PersonalSiteInclusion, personalSiteConfiguration.PersonalSiteFormat, readers, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
		}
	}

	[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
	private sealed class BackupBehaviorAttribute : IisWebServiceApplicationProxyBackupBehaviorAttribute
	{
		private bool lmtRepopulationJobStateChanged;

		private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => base.ServiceApplicationProxy as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;

		public override void AddChildObjects(SPBackupRestoreObject self)
		{
			foreach (SPJobDefinition jobDefinition in Microsoft.Office.Server.Administration.UserProfileService.Service.JobDefinitions)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob userProfileApplicationProxyJob = jobDefinition as Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob;
				if (userProfileApplicationProxyJob != null && userProfileApplicationProxyJob.UserProfileApplicationProxyId == UserProfileApplicationProxy.Id)
				{
					userProfileApplicationProxyJob.AddBackupObjects(self);
				}
			}
			base.AddChildObjects(self);
		}

		public override bool OnPreRestore(object sender, SPRestoreInformation args)
		{
			if (UserProfileApplicationProxy != null && !MBUtilities.RunningWithinHTTPGetRequestContext())
			{
				Microsoft.Office.Server.UserProfiles.LMTRepopulationJob job = UserProfileApplicationProxy.GetJob<Microsoft.Office.Server.UserProfiles.LMTRepopulationJob>();
				if (job != null && !job.IsDisabled)
				{
					lmtRepopulationJobStateChanged = true;
					job.IsDisabled = true;
					job.Update();
				}
			}
			return base.OnPreRestore(sender, args);
		}

		public override bool OnPostRestore(object sender, SPRestoreInformation args)
		{
			bool result = base.OnPostRestore(sender, args);
			if (UserProfileApplicationProxy != null && !MBUtilities.RunningWithinHTTPGetRequestContext() && lmtRepopulationJobStateChanged)
			{
				Microsoft.Office.Server.UserProfiles.LMTRepopulationJob job = UserProfileApplicationProxy.GetJob<Microsoft.Office.Server.UserProfiles.LMTRepopulationJob>();
				if (job != null)
				{
					job.IsDisabled = false;
					job.Update();
				}
			}
			return result;
		}

		public override bool OnAbort(object sender, SPBackupRestoreInformation args)
		{
			bool result = base.OnAbort(sender, args);
			if (UserProfileApplicationProxy != null && !MBUtilities.RunningWithinHTTPGetRequestContext() && lmtRepopulationJobStateChanged)
			{
				Microsoft.Office.Server.UserProfiles.LMTRepopulationJob job = UserProfileApplicationProxy.GetJob<Microsoft.Office.Server.UserProfiles.LMTRepopulationJob>();
				if (job != null)
				{
					job.IsDisabled = false;
					job.Update();
				}
			}
			return result;
		}
	}

	private const string MicrosoftOfficeServerDirectoryAssemblyName = "Microsoft.Office.Server.Directory.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	private const string c_UserProfileTaxonomySessionKey = "__UserProfile_TaxonomySession__";

	private const string c_UserProfileApplicationPropertiesKey = "__UserProfile_ApplicationProperties__";

	[Persisted]
	private SPServiceLoadBalancer m_LoadBalancer;

	[Persisted]
	private Dictionary<int, string[]> m_SocialSecurityTrimmers = new Dictionary<int, string[]>();

	[Persisted]
	private int m_SearchSecurityTrimmerTimeout = 1500;

	[Persisted]
	private int m_ImportConnAsyncTimeout = 1000;

	[Persisted]
	private int m_LdapConnectionTimeout = 120;

	[Persisted]
	private bool m_membershipSyncEnabled;

	[Persisted]
	private int m_WSSProfileBatchSize = 200;

	private static readonly TimeSpan CachedUpaModeExpiryDuration = TimeSpan.FromHours(1.0);

	[Persisted]
	private UPAConnectionMode m_upaMode;

	[Persisted]
	private UPAConnectionMode m_cachedUpaMode;

	[Persisted]
	private DateTime m_cachedUpaModeExpiry = DateTime.MinValue;

	[Persisted]
	private int m_siteSyncMaxRetryCount = 10;

	private bool? m_ImportExportPostProcessingPerfEnabled;

	private Guid? m_applicationId;

	private bool? m_SocialDBIsSqlAzure;

	private bool m_IsProfileAdminCheckCached;

	private bool m_IsProfileAdmin;

	public override string TypeName => StringResourceManager.GetString("UserProfileApplicationProxyTypeName");

	internal bool ImportExportPostProcessingPerfEnabled
	{
		get
		{
			if (!m_ImportExportPostProcessingPerfEnabled.HasValue)
			{
				m_ImportExportPostProcessingPerfEnabled = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ImportExportPostProcessingPerf);
			}
			return m_ImportExportPostProcessingPerfEnabled.Value;
		}
	}

	internal Configuration ClientConfiguration => OpenClientConfiguration(SPUtility.GetCurrentGenericSetupPath("WebClients\\Profile"));

	private IEnumerable<Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob> JobDefinitions
	{
		get
		{
			foreach (SPJobDefinition jobDefinition in Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob.ParentService.JobDefinitions)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob job = jobDefinition as Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob;
				if (job != null && job.UserProfileApplicationProxyId == base.Id)
				{
					yield return job;
				}
			}
		}
	}

	internal Dictionary<int, string[]> SocialSecurityTrimmers
	{
		get
		{
			return m_SocialSecurityTrimmers;
		}
		set
		{
			m_SocialSecurityTrimmers = value;
		}
	}

	public int SearchSecurityTrimmerTimeout
	{
		get
		{
			return m_SearchSecurityTrimmerTimeout;
		}
		set
		{
			m_SearchSecurityTrimmerTimeout = value;
		}
	}

	public int ImportConnAsyncTimeout
	{
		get
		{
			return m_ImportConnAsyncTimeout;
		}
		set
		{
			m_ImportConnAsyncTimeout = value;
		}
	}

	public int LdapConnectionTimeout
	{
		get
		{
			return m_LdapConnectionTimeout;
		}
		set
		{
			m_LdapConnectionTimeout = value;
		}
	}

	public bool MembershipSyncEnabled
	{
		get
		{
			return m_membershipSyncEnabled;
		}
		set
		{
			throw new NotImplementedException();
		}
	}

	public int WSSProfileBatchSize
	{
		get
		{
			return m_WSSProfileBatchSize;
		}
		set
		{
			if (value < 10 || value > 1000)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_WSSProfileBatchSize = value;
		}
	}

	public UPAConnectionMode ConnectedUpaMode
	{
		get
		{
			return m_upaMode;
		}
		set
		{
			m_upaMode = value;
		}
	}

	public int SiteSyncMaxRetryCount
	{
		get
		{
			return m_siteSyncMaxRetryCount;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_siteSyncMaxRetryCount = value;
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
			if (userProfileApplication != null)
			{
				return userProfileApplication;
			}
			throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: UserProfileApplicationProxy.UserProfileApplication has null upa");
		}
	}

	internal SPServiceApplicationProxyGroup ServiceApplicationProxyGroup
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
			if (userProfileApplication != null)
			{
				return userProfileApplication.ServiceApplicationProxyGroup;
			}
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			if (sPServiceApplicationProxyGroup.Contains(this))
			{
				return sPServiceApplicationProxyGroup;
			}
			foreach (SPServiceApplicationProxyGroup serviceApplicationProxyGroup in SPFarm.Local.ServiceApplicationProxyGroups)
			{
				if (serviceApplicationProxyGroup.Contains(this))
				{
					return serviceApplicationProxyGroup;
				}
			}
			return sPServiceApplicationProxyGroup;
		}
	}

	private Microsoft.Office.Server.Administration.PartitionPropertiesCache PartitionPropertiesCache
	{
		get
		{
			Microsoft.Office.Server.Administration.PartitionPropertiesCache partitionPropertiesCache = Microsoft.Office.Server.Administration.PartitionPropertiesCache.GetPartitionPropertiesCache(this);
			if (partitionPropertiesCache == null)
			{
				ULS.SendTraceTag(8245518u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache is null");
				throw new UserProfileApplicationNotAvailableException("PartitionPropertiesCache is null");
			}
			return partitionPropertiesCache;
		}
	}

	public bool SupportsParallelTenantProvisioning => true;

	private static Version ApplicationProxyVersion => new Version(FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion);

	internal static bool IsProfileDBConnectionfromAppEnabled => Microsoft.Office.Server.Administration.UserProfileApplication.IsFlightEnabled(ExpFeatureId.ProfileDBConnectionFromApp);

	internal string ProfileDBConnectionString
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	internal SqlSession SocialDBSqlSession
	{
		get
		{
			if (!m_SocialDBIsSqlAzure.HasValue)
			{
				m_SocialDBIsSqlAzure = IsConnectionSqlAzure(ApplicationProperties.SocialDatabaseConnectionString);
			}
			return new SqlSession(ApplicationProperties.SocialDatabaseConnectionString, SqlSessionIdentity.Process, 0, bindReqGuid: true, m_SocialDBIsSqlAzure.Value);
		}
	}

	internal int DaysWorthOfEventsToKeep => ApplicationProperties.DaysWorthOfEventsToKeep;

	internal List<Guid> PartitionIDs => new List<Guid>(PartitionPropertiesCache.GetPartitionIds());

	internal int InstalledDefaultLanguage => ApplicationProperties.ProfileStoreLanguage;

	internal int DefaultCollationId => ApplicationProperties.ProfileStoreCollationId;

	internal bool YammerEnabled => ApplicationProperties.YammerEnabled;

	internal Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus RemotePersonalSitePages => ApplicationProperties.RemotePersonalSitePages;

	private static TaxonomySession CachedTaxonomySession
	{
		get
		{
			TaxonomySession result = null;
			if (HttpContext.Current != null)
			{
				result = (TaxonomySession)HttpContext.Current.Items["__UserProfile_TaxonomySession__"];
			}
			return result;
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["__UserProfile_TaxonomySession__"] = value;
			}
		}
	}

	internal string ILMMachineName
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
			if (userProfileApplication != null)
			{
				return userProfileApplication.ILMMachineName;
			}
			return ApplicationProperties.ILMMachineName;
		}
	}

	internal int FIMWebClientTimeOut
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
			if (userProfileApplication != null)
			{
				return userProfileApplication.FIMWebClientTimeOut;
			}
			return 300000;
		}
	}

	internal bool UseOnlyPreferredDomainControllers => ApplicationProperties.UseOnlyPreferredDomainControllers;

	internal bool IsIlmFullyConfigured
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
			if (userProfileApplication != null)
			{
				return userProfileApplication.IsIlmFullyConfigured;
			}
			return ApplicationProperties.IsIlmFullyConfigured;
		}
	}

	internal SPSchedule UserProfileChangeJobSchedule => SPSchedule.FromString(ApplicationProperties.ChangeJobSchedule);

	internal string ProfileDatabaseSchemaVersion => ApplicationProperties.ProfileDatabaseSchemaVersion;

	internal bool? IsClaimProvider => ApplicationProperties.IsClaimProvider;

	public bool IsSynchronizationRunning => ApplicationProperties.IsSynchronizationRunning;

	internal bool IgnoreIsActiveFlag => ApplicationProperties.IgnoreIsActiveFlag;

	internal bool IsInitialDataPopulated => ApplicationProperties.IsInitialDataPopulated;

	internal int PerfmonInstanceHandle => ApplicationProperties.PerfmonInstanceHandle;

	internal Guid AppID
	{
		get
		{
			if (!m_applicationId.HasValue)
			{
				Guid applicationId = Guid.Empty;
				if (!TryGetApplicationId(out applicationId))
				{
					ULS.SendTraceTag(8245519u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Could not get application Id from proxy.");
				}
				m_applicationId = applicationId;
			}
			return m_applicationId.Value;
		}
	}

	internal SPObjectStatus AppStatus => ApplicationProperties.AppStatus;

	internal bool IsHosted => ApplicationProperties.PartitionOptions != SPPartitionOptions.UnPartitioned;

	internal bool IsUpscaleILMUsed => ApplicationProperties.IsUpscaleILMUsed;

	internal bool NoILMUsed => ApplicationProperties.NoILMUsed;

	internal bool IsUsersOnlyILMImport => ApplicationProperties.IsUsersOnlyILMImport;

	internal bool IsCrossForestADImport => ApplicationProperties.IsCrossForestADImport;

	internal bool SkipBDCImport => ApplicationProperties.SkipBDCImport;

	internal bool NetBIOSDomainNamesEnabled => ApplicationProperties.NetBIOSDomainNamesEnabled;

	internal int FeedCacheTTLHours => ApplicationProperties.FeedCacheTTLHours;

	internal int FeedCacheLMTTTLDeltaHours => ApplicationProperties.FeedCacheLMTTTLDeltaHours;

	internal Guid Secret => ApplicationProperties.Secret;

	internal int FeedCacheMaxPostLength => ApplicationProperties.FeedCacheMaxPostLength;

	internal int FeedCacheMaxPostMentions => ApplicationProperties.FeedCacheMaxPostMentions;

	internal int FeedCacheMaxPostTags => ApplicationProperties.FeedCacheMaxPostTags;

	internal bool FeedCacheRefPostsAsync => ApplicationProperties.FeedCacheRefPostsAsync;

	internal int FeedCacheSPRequestsPerMention => ApplicationProperties.FeedCacheSPRequestsPerMention;

	internal int FeedCacheLookupTimeoutMs => ApplicationProperties.FeedCacheLookupTimeoutMs;

	internal int PeopleFollowingLimit => ApplicationProperties.PeopleFollowingLimit;

	internal int DocumentsFollowingLimit => ApplicationProperties.DocumentsFollowingLimit;

	internal int SitesFollowingLimit => ApplicationProperties.SitesFollowingLimit;

	internal bool DisableAddCommentWebService => ApplicationProperties.DisableAddCommentWebService;

	internal bool DisableProfileCreationWebServicesForTenants => ApplicationProperties.DisableProfileCreationWebServicesForTenants;

	internal int SecTrimCacheMaxTTLMinutes => ApplicationProperties.SecTrimCacheMaxTTLMinutes;

	internal int SecTrimCacheNonAuthoritativeAccessTTLMinutes => ApplicationProperties.SecTrimCacheNonAuthoritativeAccessTTLMinutes;

	internal int SecTrimCacheThrottledTTLMinutes => ApplicationProperties.SecTrimCacheThrottledTTLMinutes;

	internal int SecTrimCacheMaxRetryCount => ApplicationProperties.SecTrimCacheMaxRetryCount;

	internal int SecTrimCacheMaxNumberOfDataItems => ApplicationProperties.SecTrimCacheMaxNumberOfDataItems;

	internal bool SecTrimCacheEnabled => ApplicationProperties.SecTrimCacheEnabled;

	internal bool SecTrimOptimizationsEnabled => ApplicationProperties.SecTrimOptimizationsEnabled;

	internal int SecTrimMaxNumberOfSocialUrls => ApplicationProperties.SecTrimMaxNumberOfSocialUrls;

	internal bool DisableProfilePictureMigration => ApplicationProperties.DisableProfilePictureMigration;

	private Microsoft.Office.Server.UserProfiles.ProfilePropertyData ApplicationProperties
	{
		get
		{
			if (base.Status != SPObjectStatus.Online)
			{
				throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: UserProfileApplicationProxy.ApplicationProperties Proxy Status is not online");
			}
			return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetDataUsingCurrentHttpContextAsCache(this, GetApplicationPropertiesFromCache, "__UserProfile_ApplicationProperties__");
		}
	}

	internal bool IsProfileAdmin
	{
		get
		{
			if (m_IsProfileAdminCheckCached)
			{
				return m_IsProfileAdmin;
			}
			return ProfileManagerBase.CanManagePeople(this);
		}
	}

	public UserProfileApplicationProxy()
	{
	}

	internal UserProfileApplicationProxy(string name, Microsoft.Office.Server.Administration.UserProfileServiceProxy serviceProxy, Uri serviceApplicationAddress, SPPartitionOptions partitionOptions)
		: base(name, serviceProxy, serviceApplicationAddress)
	{
		base.Status = SPObjectStatus.Provisioning;
		SPServiceApplicationProxyUtilities.SetPartitionOptions(this, partitionOptions);
		m_LoadBalancer = new SPRoundRobinServiceLoadBalancer(serviceApplicationAddress);
	}

	public override void Provision()
	{
		if (SPObjectStatus.Provisioning != base.Status)
		{
			base.Status = SPObjectStatus.Provisioning;
			Update();
		}
		m_LoadBalancer.Provision();
		InstallJobs();
		base.Provision();
		base.Status = SPObjectStatus.Online;
		Update();
		try
		{
			Dictionary<int, KeyValuePair<string, NameValueCollection>> registeredInfo = PluggableSocialSecurityTrimmerManager.GetRegisteredInfo(base.Id);
			if (registeredInfo == null || registeredInfo.Keys.Count == 0)
			{
				string assemblyQualifiedName = typeof(Microsoft.Office.Server.SocialData.SocialSecurityTrimmer).AssemblyQualifiedName;
				PluggableSocialSecurityTrimmerManager.RegisterPluggableSecurityTrimmer(this, 0, assemblyQualifiedName, new NameValueCollection());
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731424119u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplicationProxy.Provision: {0}", ex.ToString());
			throw new UserProfileException(StringResourceManager.GetString("UserProfilePowerShell_NoPlugInForSpecifiedPlugInId"), ex);
		}
	}

	public override void Unprovision(bool deleteData)
	{
		if (SPObjectStatus.Unprovisioning != base.Status)
		{
			base.Status = SPObjectStatus.Unprovisioning;
			Update();
		}
		m_LoadBalancer.Unprovision();
		RemoveJobs();
		base.Unprovision(deleteData);
		base.Status = SPObjectStatus.Disabled;
		Update();
	}

	internal Microsoft.Office.Server.UserProfiles.ProfilePropertyServiceClient GetProfilePropertyServiceClient()
	{
		return new Microsoft.Office.Server.UserProfiles.ProfilePropertyServiceClient(this, m_LoadBalancer);
	}

	internal Microsoft.Office.Server.UserProfiles.ProfileDBCacheServiceClient GetProfileDBCacheServiceClient()
	{
		return new Microsoft.Office.Server.UserProfiles.ProfileDBCacheServiceClient(this, m_LoadBalancer);
	}

	internal Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient GetFeedCacheServiceClient()
	{
		return new Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient(this, m_LoadBalancer);
	}

	internal T GetJob<T>() where T : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
	{
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob jobDefinition in JobDefinitions)
		{
			T val = jobDefinition as T;
			if (val != null)
			{
				return val;
			}
		}
		return null;
	}

	internal bool JobExists(Type type)
	{
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob jobDefinition in JobDefinitions)
		{
			if (type == jobDefinition.GetType())
			{
				return true;
			}
		}
		return false;
	}

	internal void InstallJobs()
	{
		foreach (Type type in Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob.Types)
		{
			InstallJob(type);
		}
		foreach (Type derivedType in Microsoft.Office.Server.UserProfiles.AssemblyHelper.GetDerivedTypes<Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob>("Microsoft.Office.Server.Directory.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"))
		{
			InstallJob(derivedType);
		}
		WSSSyncUsageDefinition.RegisterUsageDefinition();
	}

	internal void InstallJob(Type type)
	{
		if (!JobExists(type))
		{
			ULS.SendTraceTag(1714581100u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Installing scheduled job '{0}' for proxy '{1}'.", type, base.Name);
			Type[] types = new Type[1] { typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy) };
			object[] parameters = new object[1] { this };
			ConstructorInfo constructor = type.GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, types, null);
			if (!(constructor == null))
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob userProfileApplicationProxyJob = constructor.Invoke(parameters) as Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob;
				userProfileApplicationProxyJob.Schedule = userProfileApplicationProxyJob.DefaultSchedule;
				userProfileApplicationProxyJob.Update();
				ULS.SendTraceTag(1714581102u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Finished installing scheduled job '{0}' for proxy '{1}'.", type, base.Name);
			}
		}
	}

	private void RemoveJobs()
	{
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob jobDefinition in JobDefinitions)
		{
			jobDefinition.Delete();
		}
	}

	internal Guid GetRawPartitionID(Guid subscriptionID)
	{
		return SPServiceApplicationProxyUtilities.GetRawPartitionId(this, subscriptionID);
	}

	internal static Guid GetRawPartitionID(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = (Microsoft.Office.Server.Administration.UserProfileApplicationProxy)serviceContext.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy));
		if (userProfileApplicationProxy == null)
		{
			throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: UserProfileApplicationProxy.GetRawPartitionID has null proxy");
		}
		Guid subscriptionID = serviceContext.SiteSubscriptionId;
		return userProfileApplicationProxy.GetRawPartitionID(subscriptionID);
	}

	internal UPAConnectionMode GetConnectedUpaMode()
	{
		if (m_upaMode != UPAConnectionMode.Auto)
		{
			return m_upaMode;
		}
		if (m_cachedUpaMode != UPAConnectionMode.Auto && m_cachedUpaModeExpiry > DateTime.UtcNow)
		{
			return m_cachedUpaMode;
		}
		m_cachedUpaMode = UPAConnectionMode.Auto;
		if (GetUserProfileApplication() != null)
		{
			m_cachedUpaMode = UPAConnectionMode.Local;
		}
		else
		{
			Microsoft.Office.Server.Administration.UserProfileServiceProxy serviceProxy = Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy;
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in serviceProxy.ApplicationProxies)
			{
				if (!(applicationProxy.Id == base.Id) && applicationProxy.GetUserProfileApplication() != null)
				{
					m_cachedUpaMode = UPAConnectionMode.CrossGeo;
				}
			}
		}
		if (m_cachedUpaMode == UPAConnectionMode.Auto)
		{
			m_cachedUpaMode = UPAConnectionMode.CrossFarm;
		}
		m_cachedUpaModeExpiry = DateTime.UtcNow.Add(CachedUpaModeExpiryDuration);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			Update();
		});
		return m_cachedUpaMode;
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplication GetUserProfileApplication()
	{
		if (AppID != Guid.Empty)
		{
			return base.Farm.GetObject(AppID) as Microsoft.Office.Server.Administration.UserProfileApplication;
		}
		return null;
	}

	internal bool TryGetUserProfileApplication(out Microsoft.Office.Server.Administration.UserProfileApplication application)
	{
		application = null;
		Guid applicationId = Guid.Empty;
		try
		{
			if (!TryGetApplicationId(out applicationId))
			{
				ULS.SendTraceTag(6554314u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Could not get application Id from proxy. Falling back to service call.");
				applicationId = ApplicationProperties.AppID;
			}
			if (applicationId == Guid.Empty)
			{
				ULS.SendTraceTag(6554315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Could not get application Id from proxy or service.");
				return false;
			}
			application = base.Farm.GetObject(applicationId) as Microsoft.Office.Server.Administration.UserProfileApplication;
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(6554316u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to get User Profile Application from proxy [Id={0}, ApplicationId={1}]: {2}.", base.Id, applicationId, ex);
		}
		return application != null;
	}

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationProxy GetProxy(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = serviceContext.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy)) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (userProfileApplicationProxy == null)
		{
			return null;
		}
		if (serviceContext.SiteSubscriptionId == SPSiteSubscriptionIdentifier.Default.Id && SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileApplicationProxy) != SPPartitionOptions.UnPartitioned)
		{
			return null;
		}
		return userProfileApplicationProxy;
	}

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationProxy GetProxy(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication)
	{
		if (userProfileApplication == null)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		Microsoft.Office.Server.Administration.UserProfileServiceProxy value = SPFarm.Local.ServiceProxies.GetValue<Microsoft.Office.Server.Administration.UserProfileServiceProxy>();
		if (value != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in value.ApplicationProxies)
			{
				Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication2 = applicationProxy.GetUserProfileApplication();
				if (userProfileApplication2 != null && userProfileApplication2.Id == userProfileApplication.Id)
				{
					return applicationProxy;
				}
			}
		}
		return null;
	}

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationProxy GetProxy(SPWebApplication webApp)
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		foreach (SPServiceApplicationProxy proxy in webApp.ServiceApplicationProxyGroup.Proxies)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = proxy as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
			if (userProfileApplicationProxy != null)
			{
				return userProfileApplicationProxy;
			}
		}
		return null;
	}

	internal void ClearPartitionCaches(Guid partitionID)
	{
		PartitionPropertiesCache.ClearPartitionProperties(partitionID);
		IncrementDataCacheVersion(this, partitionID);
	}

	internal bool DoesTenantExist(Guid partitionId)
	{
		try
		{
			PartitionPropertiesCache.GetPartitionProperties(partitionId);
			return true;
		}
		catch (PartitionNotFoundException)
		{
			return false;
		}
	}

	internal Microsoft.Office.Server.Administration.PartitionProperties GetPartitionProperties(Guid partitionId)
	{
		try
		{
			return PartitionPropertiesCache.GetPartitionProperties(partitionId);
		}
		catch (PartitionNotFoundException)
		{
			return null;
		}
	}

	internal static void IncrementDataCacheVersion(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		userProfileApplicationProxy.ClearDataCache(partitionID);
	}

	internal static void ClearPluggableSocialSecurityTrimmerSettingsCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		userProfileApplicationProxy.GetDataCache(partitionID).ClearPluggableSocialSecurityTrimmerSettingsCache();
	}

	private DataCache GetDataCache(Guid partitionID)
	{
		return Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.GetDataCache(this, partitionID);
	}

	internal void ClearDataCache(Guid partitionID)
	{
		Microsoft.Office.Server.Administration.UserProfileServiceProxy.ClearDataCache(this, partitionID);
	}

	internal ProfilePropertyManager GetProfilePropertyManager(Guid partitionID)
	{
		return GetDataCache(partitionID).ProfilePropertyManager;
	}

	internal ProfileSubtypeManager GetProfileSubtypeManager(Guid partitionID)
	{
		return GetDataCache(partitionID).ProfileSubtypeManager;
	}

	internal PropertyDataTypeCollection GetPropertyDataTypeCollection(Guid partitionID)
	{
		return GetDataCache(partitionID).PropertyDataTypeCollection;
	}

	internal PrivacyPolicyManager GetPrivacyPolicyManager(Guid partitionID)
	{
		return GetDataCache(partitionID).PrivacyPolicyManager;
	}

	internal Microsoft.Office.Server.UserProfiles.ProfileMasterCache GetProfileMasterCache(Guid partitionID)
	{
		return GetDataCache(partitionID).ProfileMasterCache;
	}

	internal ActivityManager GetActivityManager(Guid partitionID)
	{
		return GetDataCache(partitionID).ActivityManager;
	}

	internal Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings GetPluggableSocialSecurityTrimmerSettings(Guid partitionID)
	{
		return GetDataCache(partitionID).PluggableSocialSecurityTrimmerSettings;
	}

	internal GlobalPersonalSitesListSyncedListLoader GetGlobalPersonalSitesListSyncedListLoader(Guid partitionID)
	{
		return GetDataCache(partitionID).GlobalPersonalSitesListSyncedListLoader;
	}

	internal Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader GetGlobalHybridPersonalSiteSyncedListLoader(Guid partitionID)
	{
		if (ServerApplication.IsSPO)
		{
			return null;
		}
		return GetDataCache(partitionID).GlobalHybridPersonalSiteSyncedListLoader;
	}

	internal PersonalizationLinksSyncedListLoader GetPersonalizationLinksSyncedListLoader(Guid partitionID)
	{
		return GetDataCache(partitionID).PersonalizationLinksSyncedListLoader;
	}

	internal PublishedLinksSyncedListLoader GetPublishedLinksSyncedListLoader(Guid partitionID)
	{
		return GetDataCache(partitionID).PublishedLinksSyncedListLoader;
	}

	internal Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration GetPersonalSiteConfiguration(Guid partitionID)
	{
		return GetDataCache(partitionID).PersonalSiteConfiguration;
	}

	internal string GetSynchronizationOUFromPartitionID(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.SynchronizationOU;
	}

	internal string GetCanonicalMySitePortalUrl(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.CanonicalMySitePortalUrl;
	}

	internal bool TryGetPartitionIDFromSynchronizationOU(string synchronizationOU, out Guid partitionId)
	{
		return PartitionPropertiesCache.TryGetPartitionPropertiesForSynchOU(synchronizationOU, out partitionId);
	}

	private static SearchServiceApplication GetSearchServiceApplication(SearchServiceApplicationProxy searchProxy)
	{
		if (searchProxy == null)
		{
			return null;
		}
		SearchServiceApplication searchServiceApplication = null;
		foreach (SPServiceApplication application in SearchService.Service.Applications)
		{
			searchServiceApplication = application as SearchServiceApplication;
			if (searchServiceApplication != null && searchServiceApplication.IsConnected(searchProxy))
			{
				return searchServiceApplication;
			}
		}
		return null;
	}

	private void SynchronizeManagedPropertyMappings(Guid partitionID, SearchServiceApplicationProxy searchAppProxy)
	{
		_ = DateTime.MaxValue;
		SearchServiceApplication searchServiceApplication = GetSearchServiceApplication(searchAppProxy);
		if (searchAppProxy != null && searchServiceApplication != null)
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				try
				{
					Schema schema = new Schema(searchServiceApplication);
					_ = schema.LastChangeTime;
				}
				catch (UnauthorizedAccessException)
				{
					ULS.SendTraceTag(1668953909u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SynchronizeManagedPropertyMappings was unable to retrieve the property mappings due to permission error");
				}
			}
		}
		if (!GetDataCache(partitionID).HasManagedPropertyMappings)
		{
			Dictionary<string, string> managedPropertyMappings = GetManagedPropertyMappings(partitionID, searchAppProxy);
			GetDataCache(partitionID).SetManagedPropertyMappings(managedPropertyMappings);
		}
	}

	private Dictionary<string, string> GetManagedPropertyMappings(Guid partitionID, SearchServiceApplicationProxy searchAppProxy)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		try
		{
			SearchServiceApplication searchServiceApplication = GetSearchServiceApplication(searchAppProxy);
			if (searchAppProxy != null && searchServiceApplication != null)
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					try
					{
						Schema schema = new Schema(searchServiceApplication);
						foreach (ManagedProperty allManagedProperty in schema.AllManagedProperties)
						{
							foreach (Mapping mapping in allManagedProperty.GetMappings())
							{
								CoreProperty propertyByURI = ProfilePropertyManager.Get(this, partitionID).GetCoreProperties().GetPropertyByURI(mapping.CrawledPropertyName);
								if (propertyByURI != null && !dictionary.ContainsKey(propertyByURI.Name) && !string.IsNullOrEmpty(allManagedProperty.Name) && !allManagedProperty.Name.StartsWith("HighConfidence", StringComparison.OrdinalIgnoreCase))
								{
									dictionary.Add(propertyByURI.Name, allManagedProperty.Name);
								}
							}
						}
					}
					catch (UnauthorizedAccessException)
					{
						ULS.SendTraceTag(1668953910u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetManagedPropertyMappings was unable to retrieve the property mappings due to permission error");
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1633907762u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "InitializeManagedPropertyMappings() Exception initialized search managed properties: {0}", ex2);
		}
		return dictionary;
	}

	internal string GetManagedPropertyMapping(Guid partitionID, string propertyName)
	{
		if (SPServiceContext.Current != null)
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = SPServiceContext.Current.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
			if (searchServiceApplicationProxy != null)
			{
				SynchronizeManagedPropertyMappings(partitionID, searchServiceApplicationProxy);
			}
		}
		return GetDataCache(partitionID).GetManagedPropertyMapping(propertyName);
	}

	internal void AddTenant(SPSiteSubscription siteSubscription, SPSite siteMySiteHost, SPPrefix personalSitePrefix, SiteNameFormat siteNameFormat, string synchronizationOU)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants);
		try
		{
			if (siteMySiteHost != null)
			{
				SPServiceContext context = SPServiceContext.GetContext(siteMySiteHost);
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = context.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy)) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
				if (userProfileApplicationProxy == null)
				{
					throw new InvalidOperationException();
				}
				if (userProfileApplicationProxy.Id != base.Id)
				{
					throw new InvalidOperationException();
				}
				if (siteMySiteHost.SiteSubscription == null)
				{
					siteSubscription.Add(siteMySiteHost);
				}
				else if (siteMySiteHost.SiteSubscription.Id != siteSubscription.Id)
				{
					throw new InvalidOperationException();
				}
			}
			Guid rawPartitionID = GetRawPartitionID(siteSubscription.Id);
			Guid guid = rawPartitionID;
			if (DoesTenantExist(guid))
			{
				throw new InvalidOperationException();
			}
			AddTenant(guid, synchronizationOU);
			if (siteMySiteHost == null)
			{
				return;
			}
			using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(siteMySiteHost.ID))
			{
				if (!sPSiteAdministration.RootWebProvisioned)
				{
					sPSiteAdministration.ApplyWebTemplate("SPSMSITEHOST#0");
				}
			}
			SetMySiteHost(guid, siteMySiteHost, personalSitePrefix, siteNameFormat);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(291334u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error adding tenant '{0}': {1}", siteSubscription.Id, ex);
			throw;
		}
	}

	private void AddTenant(Guid partitionId, string synchronizationOU)
	{
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants);
		if (string.IsNullOrWhiteSpace(synchronizationOU))
		{
			synchronizationOU = null;
		}
		else
		{
			synchronizationOU = synchronizationOU.Trim();
			if (synchronizationOU.Length > 400)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("Exception_mylinks_cs20"), new object[1] { 400 }), "synchronizationOU");
			}
		}
		Microsoft.Office.Server.UserProfiles.TenantManager tenantManager = new Microsoft.Office.Server.UserProfiles.TenantManager(this);
		if (Microsoft.Office.Server.UserProfiles.TenantManager.IsUPABackgroundOperationsJobDeleteTenantFlightEnabled)
		{
			tenantManager.AddTenant(partitionId);
		}
		else
		{
			tenantManager.Add(partitionId);
		}
		PartitionPropertiesCache.ClearPartitionProperties(partitionId);
		DataCache dataCache = GetDataCache(partitionId);
		if (synchronizationOU != null)
		{
			dataCache.PartitionProperties.SynchronizationOU = synchronizationOU;
		}
		SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> userAcl = dataCache.UserAcl;
		if (userAcl != null)
		{
			string value = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
			userAcl.Add(value, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.None);
			SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
			value = SPClaimProviderManager.Local.EncodeClaim(claim);
			userAcl.Add(value, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.None);
			dataCache.SetUserAcl(userAcl, enforceAccessCheck: false);
		}
	}

	internal void ClearCachedProfileProperties()
	{
		ULS.SendTraceTag(5019344u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplicationProxy::ClearCachedProfileProperties -- Clearing cached property data for proxy [Id={0}].", base.Id);
		PartitionPropertiesCache.ClearPartitionProperties(Guid.Empty);
	}

	internal void UpdateTenant(SPSiteSubscription siteSubscription, SPSite siteMySiteHost, SPPrefix personalSitePrefix, SiteNameFormat siteNameFormat, string synchronizationOU)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants);
		try
		{
			Guid rawPartitionID = GetRawPartitionID(siteSubscription.Id);
			Guid guid = rawPartitionID;
			if (!DoesTenantExist(guid))
			{
				throw new InvalidOperationException();
			}
			if (synchronizationOU != null)
			{
				if (TryGetPartitionIDFromSynchronizationOU(synchronizationOU, out var partitionId) && guid != partitionId)
				{
					throw new InvalidOperationException();
				}
				GetDataCache(guid).PartitionProperties.SynchronizationOU = synchronizationOU;
			}
			if (siteMySiteHost != null)
			{
				SPServiceContext context = SPServiceContext.GetContext(siteMySiteHost);
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = context.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy)) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
				if (userProfileApplicationProxy == null)
				{
					throw new InvalidOperationException();
				}
				if (userProfileApplicationProxy.Id != base.Id)
				{
					throw new InvalidOperationException();
				}
				if (siteMySiteHost.SiteSubscription == null)
				{
					siteSubscription.Add(siteMySiteHost);
				}
				else if (siteMySiteHost.SiteSubscription.Id != siteSubscription.Id)
				{
					throw new InvalidOperationException();
				}
				using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(siteMySiteHost.ID))
				{
					if (!sPSiteAdministration.RootWebProvisioned)
					{
						sPSiteAdministration.ApplyWebTemplate("SPSMSITEHOST#0");
					}
				}
				Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration instanceForProxy = Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration.GetInstanceForProxy(this, guid);
				if (siteNameFormat == SiteNameFormat.UNKNOWN)
				{
					siteNameFormat = instanceForProxy.PersonalSiteFormat;
				}
				SetMySiteHost(guid, siteMySiteHost, personalSitePrefix, siteNameFormat);
			}
			ClearDataCache(guid);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(291336u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error updating tenant '{0}': {1}", siteSubscription.Id, ex);
			throw;
		}
	}

	internal void RemoveTenant(SPSiteSubscription siteSubscription)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		RemoveTenant(GetRawPartitionID(siteSubscription.Id));
	}

	internal void RemoveTenant(Guid rawPartitionID)
	{
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants);
		try
		{
			if (!DoesTenantExist(rawPartitionID))
			{
				throw new InvalidOperationException();
			}
			Microsoft.Office.Server.UserProfiles.TenantManager tenantManager = new Microsoft.Office.Server.UserProfiles.TenantManager(this);
			tenantManager.Remove(rawPartitionID);
			ClearDataCache(rawPartitionID);
			PartitionPropertiesCache.ClearPartitionProperties(rawPartitionID);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(291337u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error removing tenant '{0}': {1}", rawPartitionID, ex);
			throw;
		}
	}

	internal void SetMySiteHost(Guid partitionID, SPSite siteMySiteHost, SPPrefix personalSitePrefix, SiteNameFormat nameFormat)
	{
		if (siteMySiteHost == null)
		{
			throw new ArgumentNullException("siteMySiteHost");
		}
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = GetPersonalSiteConfiguration(partitionID);
		string strInclusion = personalSiteConfiguration.PersonalSiteInclusion;
		if (personalSitePrefix != null)
		{
			strInclusion = personalSitePrefix.Name;
		}
		if (nameFormat == SiteNameFormat.UNKNOWN)
		{
			nameFormat = personalSiteConfiguration.PersonalSiteFormat;
		}
		Microsoft.Office.Server.Administration.UserProfileApplication.CreatePersonalSiteQuotaTemplate();
		string strCanonicalMySitePortalUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(siteMySiteHost.Url);
		personalSiteConfiguration.CommitPersonalSiteSettings(strCanonicalMySitePortalUrl, strInclusion, nameFormat, personalSiteConfiguration.PersonalSiteReaders, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
	}

	private static bool IsConnectionSqlAzure(string connectionString)
	{
		SqlSession sqlSession = new SqlSession(connectionString);
		return sqlSession.IsSqlAzure;
	}

	internal SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string dbSchema, out bool isDefaultSchema)
	{
		return PartitionPropertiesCache.GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
	}

	internal SqlSession GetProfileDatabaseSqlSessionForNewTenant(Guid partitionId, out string schemaName)
	{
		return PartitionPropertiesCache.GetProfileDatabaseSqlSessionForNewTenant(partitionId, out schemaName);
	}

	internal SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string dbSchema)
	{
		bool isDefaultSchema;
		return GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
	}

	internal IEnumerable<Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair> GetProfileDatabaseSqlSessions()
	{
		return PartitionPropertiesCache.GetProfileDatabaseSqlSessions();
	}

	internal static List<string> GetMinDBConnectionStrings()
	{
		List<string> list = new List<string>();
		foreach (SPContentDatabase item in SPServiceDataMap.GetAllServiceDataDsn(ServiceExtensionType.UserProfile))
		{
			if (item.Status == SPObjectStatus.Online)
			{
				list.Add(item.DatabaseConnectionString);
			}
		}
		return list;
	}

	internal SqlSession GetProfileDatabaseSqlSession(out string dbSchema)
	{
		return GetProfileDatabaseSqlSession(Guid.Empty, out dbSchema);
	}

	internal SqlSession GetProfileDatabaseSqlSession(out string dbSchema, out bool isDefaultSchema)
	{
		return GetProfileDatabaseSqlSession(Guid.Empty, out dbSchema, out isDefaultSchema);
	}

	internal string GetProfileDatabaseConnectionString(Guid partitionId, out string schemaName)
	{
		bool isDefaultSchema;
		return GetProfileDatabaseConnectionString(partitionId, out schemaName, out isDefaultSchema);
	}

	internal string GetProfileDatabaseConnectionString(Guid partitionId, out string schemaName, out bool isDefaultSchema)
	{
		bool isUpaSchema;
		return PartitionPropertiesCache.GetProfileDatabaseConnectionString(partitionId, out schemaName, out isDefaultSchema, out isUpaSchema);
	}

	internal List<Microsoft.Office.Server.Administration.MySiteHostRecord> EnumMySiteHostBucket(int bucketNumber, int bucketSize)
	{
		return PartitionPropertiesCache.EnumMySiteHostBucket(bucketNumber, bucketSize);
	}

	internal TaxonomySession GetTaxonomySession(SPServiceContext serviceContext)
	{
		TaxonomySession taxonomySession = CachedTaxonomySession;
		if (taxonomySession == null || taxonomySession.Context.ServiceContext.SiteSubscriptionId.Id != serviceContext.SiteSubscriptionId.Id)
		{
			if (taxonomySession != null)
			{
				ULS.SendTraceTag(5259284u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetTaxonomySession: new TaxonomySession being created for subscriptionId '{0}'; discarding existing session for subscriptionId '{1}'..", serviceContext.SiteSubscriptionId.Id.ToString(), taxonomySession.Context.ServiceContext.SiteSubscriptionId.Id.ToString());
			}
			taxonomySession = (CachedTaxonomySession = new TaxonomySession(serviceContext));
		}
		return taxonomySession;
	}

	internal TaxonomySession GetTaxonomySession(Guid partitionID)
	{
		TaxonomySession taxonomySession = CachedTaxonomySession;
		if (taxonomySession == null || taxonomySession.Context.ServiceContext.SiteSubscriptionId.Id != partitionID)
		{
			if (taxonomySession != null)
			{
				ULS.SendTraceTag(5259285u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetTaxonomySession: new TaxonomySession being created for subscriptionId '{0}'; discarding existing session for subscriptionId '{1}'..", partitionID.ToString(), taxonomySession.Context.ServiceContext.SiteSubscriptionId.Id.ToString());
			}
			taxonomySession = (CachedTaxonomySession = Microsoft.Office.Server.Administration.UserProfileApplication.GetTaxonomySession(partitionID, ServiceApplicationProxyGroup));
		}
		return taxonomySession;
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	internal Group GetDefaultTaxonomyGroupForProfileProperties(Guid partitionID)
	{
		if (GetTaxonomySession(partitionID) == null || GetTaxonomySession(partitionID).DefaultKeywordsTermStore == null)
		{
			return null;
		}
		try
		{
			return GetTaxonomySession(partitionID).DefaultKeywordsTermStore.Groups[StringResourceManager.GetString("TaxonomyTermGroupName_For_Profile_Property")];
		}
		catch (ArgumentOutOfRangeException)
		{
			Group group = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				string name = WindowsIdentity.GetCurrent().Name;
				TermStore defaultKeywordsTermStore = GetTaxonomySession(partitionID).DefaultKeywordsTermStore;
				ULS.SendTraceTag(1698002035u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Adding {0} as termstore administrator.", name);
				defaultKeywordsTermStore.AddTermStoreAdministrator(name);
				defaultKeywordsTermStore.CommitAll();
				group = GetTaxonomySession(partitionID).DefaultKeywordsTermStore.CreateGroup(StringResourceManager.GetString("TaxonomyTermGroupName_For_Profile_Property"));
				if (group != null)
				{
					group.TermStore.CommitAll();
				}
			});
			return group;
		}
	}

	internal static string ReplaceBadMetadataCharacters(string s)
	{
		string text = ";<>|\"\t" + char.ConvertFromUtf32(65534) + char.ConvertFromUtf32(65535);
		for (int i = 0; i < s.Length; i = checked(i + 1))
		{
			char c = s[i];
			if (char.IsControl(c) || text.Contains(c.ToString()))
			{
				s = s.Replace(c, '_');
			}
		}
		return s;
	}

	internal bool CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		return CheckAdministrationAccess(rights, requireAllRights: true);
	}

	internal bool CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights, bool requireAllRights)
	{
		SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights> administratorAcl = ApplicationProperties.AdministratorAcl;
		if (administratorAcl.DoesUserHavePermissions(rights))
		{
			return true;
		}
		if (!requireAllRights)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights userProfileApplicationAdminRights = administratorAcl.EffectivePermissions();
			if (0 != (userProfileApplicationAdminRights & rights))
			{
				return true;
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
		if (userProfileApplication != null)
		{
			return userProfileApplication.CheckAdministrationAccess(rights, requireAllRights);
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights peopleCrawlAdminOverrideRights = Microsoft.Office.Server.Administration.UserProfileApplication.GetPeopleCrawlAdminOverrideRights(rights);
		if (peopleCrawlAdminOverrideRights != Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None && administratorAcl.DoesUserHavePermissions(peopleCrawlAdminOverrideRights))
		{
			return true;
		}
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(this) == SPPartitionOptions.UnPartitioned)
		{
			return false;
		}
		return Microsoft.Office.Server.Administration.UserProfileApplication.CheckTenantAdminAccess(rights);
	}

	internal void DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		if (!CheckAdministrationAccess(rights))
		{
			throw new UnauthorizedAccessException();
		}
	}

	public void UpdateRemotePersonalSitePages(Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus remoteStatus)
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
		if (userProfileApplication != null && checked((uint)userProfileApplication.RemotePersonalSitePages != (uint)remoteStatus))
		{
			ULS.SendTraceTag(7153224u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Updating RemotePersonalSitePages, clearing all proxy caches");
			userProfileApplication.RemotePersonalSitePages = remoteStatus;
			userProfileApplication.Update();
			ClearCachedProfileProperties();
		}
	}

	public void UpdateYammerSwitch(bool activateYammer)
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = GetUserProfileApplication();
		if (userProfileApplication != null && activateYammer != userProfileApplication.YammerEnabled)
		{
			ULS.SendTraceTag(9032578u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0} Yammer switch on user profile application {1}", activateYammer ? "Activate" : "Deactivate", AppID);
			userProfileApplication.YammerEnabled = activateYammer;
			userProfileApplication.Update();
			ClearCachedProfilePropertiesOnAllProxies();
		}
	}

	private void ClearCachedProfilePropertiesOnAllProxies()
	{
		if (!(Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null))
		{
			return;
		}
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
		{
			if (applicationProxy != null && applicationProxy.AppID == GetUserProfileApplication().Id)
			{
				applicationProxy.ClearCachedProfileProperties();
			}
		}
	}

	internal static bool IsAvailable(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = serviceContext.GetDefaultProxy(typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy)) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (userProfileApplicationProxy == null)
		{
			return false;
		}
		if (userProfileApplicationProxy.Status != SPObjectStatus.Online)
		{
			return false;
		}
		try
		{
			Guid rawPartitionID = GetRawPartitionID(serviceContext);
			Guid guid = rawPartitionID;
			if (guid == SPServiceApplicationUtilities.DefaultPartitionId && SPServiceApplicationProxyUtilities.GetPartitionOptions(userProfileApplicationProxy) != SPPartitionOptions.UnPartitioned)
			{
				return false;
			}
			if (!userProfileApplicationProxy.DoesTenantExist(guid))
			{
				return false;
			}
		}
		catch (UserProfileException ex)
		{
			ULS.SendTraceTag(1668101753u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application Proxy failed to retrieve partitions from User Profile Application: {0}", ex);
			return false;
		}
		return true;
	}

	private Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetApplicationPropertiesFromCache()
	{
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData profilePropertyData = PartitionPropertiesCache.GetProfilePropertyData();
		if (profilePropertyData == null)
		{
			ULS.SendTraceTag(5793692u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfilePropertyCache could not be refreshed for UPA Proxy [Id={0}].", base.Id);
			throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: UserProfileApplicationProxy.ApplicationProperties ProfilePropertyCache does not have " + base.Id.ToString());
		}
		return profilePropertyData;
	}

	internal static bool IsCompatibleDatabaseSchema(Microsoft.Office.Server.UserProfiles.ProfilePropertyData propertyData)
	{
		if (IsVersionInRange(Microsoft.Office.Server.Administration.UserProfileApplication.ProfileServiceBackwardsCompatibleVersion, Microsoft.Office.Server.Administration.UserProfileApplication.ProfileServiceVersion, new Version(propertyData.ProfileDatabaseBackwardsCompatibleSchemaVersion), new Version(propertyData.ProfileDatabaseSchemaVersion)))
		{
			return IsVersionInRange(Microsoft.Office.Server.Administration.UserProfileApplication.SocialServiceBackwardsCompatibleVersion, Microsoft.Office.Server.Administration.UserProfileApplication.SocialServiceVersion, new Version(propertyData.SocialDatabaseBackwardsCompatibleSchemaVersion), new Version(propertyData.SocialDatabaseSchemaVersion));
		}
		return false;
	}

	private static bool IsVersionInRange(Version backwardsCompatibleVersion, Version version, Version versionLower, Version versionUpper)
	{
		if (version >= versionLower)
		{
			return backwardsCompatibleVersion <= versionUpper;
		}
		return false;
	}

	internal string GetMySitePortalUrl(SPUrlZone zone, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetMySitePortalUrl(zone, partitionID);
	}

	internal string GetMySitePortalUrl(SPUrlZone zone, Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.GetMySitePortalUrl(zone);
	}

	internal string GetPreviousMySitePortalUrl(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.PreviousMySitePortalUrl;
	}

	internal void SetPreviousMySitePortalUrl(string url, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.PreviousMySitePortalUrl = url;
	}

	internal int GetMySiteHostCompatibilityLevel(Guid partitionId)
	{
		return GetDataCache(partitionId).PartitionProperties.MySiteHostCompatibilityLevel;
	}

	public bool MySiteHostMicrofeedEnabled(Guid partitionId)
	{
		return GetDataCache(partitionId).PartitionProperties.MySiteHostMicrofeedEnabled;
	}

	internal string GetMySiteEmailSenderName(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.MySiteEmailSenderName;
	}

	internal string GetSearchCenterUrl(SPUrlZone zone, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetSearchCenterUrl(zone, partitionID);
	}

	internal string GetSearchCenterUrl(SPUrlZone zone, Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.GetSearchCenterUrl(zone);
	}

	internal bool CheckUserAccess(SPServiceContext serviceContext, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return CheckUserAccess(partitionID, rights);
	}

	internal bool CheckUserAccess(Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
	{
		try
		{
			return GetDataCache(partitionID).CheckUserAccess(rights);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1667839330u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failure checking user access permissions for User Profile Application Proxy '{0}'. Exception: {1}", base.Name, ex.ToString());
			return false;
		}
	}

	internal void DemandUserAccess(SPServiceContext serviceContext, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		DemandUserAccess(partitionID, rights);
	}

	internal void DemandUserAccess(Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
	{
		GetDataCache(partitionID).DemandUserAccess(rights);
	}

	internal SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> GetUserAcl(Guid partitionID)
	{
		return GetDataCache(partitionID).UserAcl;
	}

	internal void SetUserAcl(Guid partitionID, SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl)
	{
		GetDataCache(partitionID).SetUserAcl(acl);
	}

	internal void SetMySiteReaders(Guid partitionID, string readers)
	{
		GetDataCache(partitionID).SetMySiteReaders(readers);
	}

	internal void SetSearchCenterUrl(string searchCenterUrl, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.CanonicalSearchCenterUrl = searchCenterUrl;
	}

	internal void SetPeopleResultsScope(int peopleResultsScope, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.PeopleResultsScope = peopleResultsScope;
	}

	internal void SetDocumentResultsScope(int documentResultsScope, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.DocumentResultsScope = documentResultsScope;
	}

	internal int GetDocumentResultsScope(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetDocumentResultsScope(partitionID);
	}

	internal int GetDocumentResultsScope(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.DocumentResultsScope;
	}

	internal int GetPeopleResultsScope(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException();
		}
		Guid rawPartitionID = GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetPeopleResultsScope(partitionID);
	}

	internal int GetPeopleResultsScope(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.PeopleResultsScope;
	}

	internal void SetMySitePortalUrl(string hostUrl, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.CanonicalMySitePortalUrl = hostUrl;
	}

	internal void SetMySiteEmailSenderName(string name, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.MySiteEmailSenderName = name;
	}

	internal bool GetNewsFeedEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.NewsFeedEnabled;
	}

	internal void SetNewsFeedEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.NewsFeedEnabled = enable;
	}

	internal bool GetMigrateO14ActivitiesEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.MigrateO14ActivitiesEnabled;
	}

	internal void SetMigrateO14ActivitiesEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.MigrateO14ActivitiesEnabled = enable;
	}

	internal bool GetMySiteMicroblogEMailsEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.MySiteMicroblogEMailsEnabled;
	}

	internal void SetMySiteMicroblogEMailsEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.MySiteMicroblogEMailsEnabled = enable;
	}

	internal bool GetMySitesPublicEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.MySitesPublicEnabled;
	}

	internal void SetMySitesPublicEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.MySitesPublicEnabled = enable;
	}

	internal bool GetAccessDelegationOnMySiteCleanupEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.AccessDelegationOnMySiteCleanupEnabled;
	}

	internal void SetAccessDelegationOnMySiteCleanupEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.AccessDelegationOnMySiteCleanupEnabled = enable;
	}

	internal string GetSecondaryMySiteOwner(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.SecondaryMySiteOwner;
	}

	internal void SetSecondaryMySiteOwner(string secondaryMySiteOwner, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.SecondaryMySiteOwner = secondaryMySiteOwner;
	}

	internal bool GetSecondaryMySiteAdminEnabled(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.SecondaryMySiteAdminEnabled;
	}

	internal void SetSecondaryMySiteAdminEnabled(bool enable, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.SecondaryMySiteAdminEnabled = enable;
	}

	internal string GetSecondaryMySiteAdmin(Guid partitionID)
	{
		return GetDataCache(partitionID).PartitionProperties.SecondaryMySiteAdmin;
	}

	internal void SetSecondaryMySiteAdmin(string secondaryMySiteAdmin, Guid partitionID)
	{
		GetDataCache(partitionID).PartitionProperties.SecondaryMySiteAdmin = secondaryMySiteAdmin;
	}

	internal void SetProfileAdminCheckCache()
	{
		m_IsProfileAdminCheckCached = true;
		m_IsProfileAdmin = ProfileManagerBase.CanManagePeople(this);
	}

	internal void FlushProfileAdminCheckCache()
	{
		m_IsProfileAdminCheckCached = false;
		m_IsProfileAdmin = false;
	}
}
