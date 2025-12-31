using System;
using System.Collections;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Serialization;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.Upgrade;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.ResourceManagement.WebServices.Client;
using Microsoft.ResourceManagement.WebServices.WSEnumeration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[BackupBehavior]
[Guid("E8D3228E-3EED-4466-925B-C10D2EC25613")]
[ServiceBehavior(InstanceContextMode = InstanceContextMode.Single, ConcurrencyMode = ConcurrencyMode.Multiple)]
internal sealed class UserProfileApplication : SPIisWebServiceApplication, IBackupRestore
{
	[Flags]
	public enum PersonalSitePagesRemoteStatus
	{
		None = 0,
		CloudStorage = 1,
		SitesPage = 2,
		DisableHybridAppLauncher = 4
	}

	internal enum ILMInstallStage
	{
		MIISPreDatabase,
		MIISPostDatabase,
		ILM,
		ILMMA,
		MOSSMA,
		Complete
	}

	[Guid("160105E3-499B-439c-B62A-1F8B6A77F94E")]
	internal class LanguageSynchronizationJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
	{
		public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_LanguageSynchronizationJobName");

		public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_LanguageSynchronizationJobDescription");

		public override SPSchedule DefaultSchedule
		{
			get
			{
				SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
				sPHourlySchedule.BeginMinute = 0;
				sPHourlySchedule.EndMinute = 59;
				return sPHourlySchedule;
			}
		}

		public LanguageSynchronizationJob()
		{
		}

		internal LanguageSynchronizationJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
			: base(application, "LanguageSynchronizationJob")
		{
		}

		public override void Execute()
		{
			if (!base.UserProfileApplication.ProfileDatabase.IsAvailable)
			{
				ULS.SendTraceTag(5821641u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "LanguageSynchronizationJob: Profile Database is not available. Job run aborted.");
			}
			else if (base.UserProfileApplication.ProfileDatabase.IsReadOnly)
			{
				ULS.SendTraceTag(5017796u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "LanguageSynchronizationJob: Profile Database is read-only. Job run aborted.");
			}
			else
			{
				base.UserProfileApplication.SynchronizeProfilePropertyLocalization();
			}
		}
	}

	[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
	private sealed class BackupBehaviorAttribute : IisWebServiceApplicationBackupBehaviorAttribute
	{
		private Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => base.ServiceApplication as Microsoft.Office.Server.Administration.UserProfileApplication;

		public override void AddChildObjects(SPBackupRestoreObject self)
		{
			foreach (SPJobDefinition jobDefinition in UserProfileApplication.Service.JobDefinitions)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationJob userProfileApplicationJob = jobDefinition as Microsoft.Office.Server.Administration.UserProfileApplicationJob;
				if (userProfileApplicationJob != null && userProfileApplicationJob.UserProfileApplicationId == UserProfileApplication.Id)
				{
					userProfileApplicationJob.AddBackupObjects(self);
				}
			}
			base.AddChildObjects(self);
		}

		public override bool OnBackup(object sender, SPBackupInformation args)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
			if (null == userProfileApplication)
			{
				return false;
			}
			userProfileApplication.StopSynchronizationService();
			return base.OnBackup(sender, args);
		}

		public override bool OnBackupComplete(object sender, SPBackupInformation args)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
			if (null == userProfileApplication)
			{
				return false;
			}
			userProfileApplication.RestartSynchronizationService();
			return base.OnBackupComplete(sender, args);
		}

		public override bool OnRestore(object sender, SPRestoreInformation args)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
			if (null == userProfileApplication)
			{
				return false;
			}
			userProfileApplication.StopSynchronizationService();
			return base.OnRestore(sender, args);
		}

		public override bool OnPostRestore(object sender, SPRestoreInformation args)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
			if (null == userProfileApplication)
			{
				return false;
			}
			if (userProfileApplication.ProfileDatabase.Status == SPObjectStatus.Online)
			{
				userProfileApplication.ProfileDatabase.Status = SPObjectStatus.Disabled;
				userProfileApplication.ProfileDatabase.Update();
			}
			if (userProfileApplication.SocialDatabase.Status == SPObjectStatus.Online)
			{
				userProfileApplication.SocialDatabase.Status = SPObjectStatus.Disabled;
				userProfileApplication.SocialDatabase.Update();
			}
			ThreadPool.QueueUserWorkItem(InstallPersonalSiteInclusion);
			if (userProfileApplication.SynchronizationDatabase != null)
			{
				userProfileApplication.SynchronizationDatabase.EnableServiceBroker();
			}
			Microsoft.Office.Server.UserProfiles.UserProfileImportJob syncJob = userProfileApplication.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
			if (null != syncJob)
			{
				userProfileApplication.RunWithConcurrencyRetries(delegate
				{
					syncJob.Delete();
					syncJob.Update();
				});
			}
			Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob ilmSyncJob = userProfileApplication.GetJob<Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob>();
			if (null != ilmSyncJob)
			{
				userProfileApplication.RunWithConcurrencyRetries(delegate
				{
					ilmSyncJob.Delete();
					ilmSyncJob.Update();
				});
			}
			return base.OnPostRestore(sender, args);
		}

		private void InstallPersonalSiteInclusion(object state)
		{
			foreach (Guid partitionID in UserProfileApplication.PartitionIDs)
			{
				UserProfileApplication.InstallPersonalSiteInclusion(partitionID);
			}
		}
	}

	private const string UserProfileTemplateName = "SQL\\SPS\\PeopleDBLoc.xml";

	private const string PersonalSiteHostDefaultPath = "my";

	private const string PersonalSiteDefaultInclusion = "personal";

	internal const string V12ID = "84F4E554-5D34-4c29-9E7E-9D4075971819";

	private const string kstrManageAppAdminLink = "ManageUserProfileServiceApplication.aspx?";

	private const string kstrPropertiesLink = "/_admin/NewProfileServiceApplicationSettings.aspx?scenarioid=CreateNewProfileServiceApplication&";

	internal const string ServiceVirtualPath = "ProfileService.svc";

	private const string ServiceRelativeInstallPath = "WebServices\\Profile";

	private const string DefaultServiceEndpointName = "http";

	private const string synchronizationStatusFileName = "SynchronizationStatus";

	private const long DefaultSyncErrorLimit = 50000L;

	internal const string SPDataAccess = "SPDataAccess";

	private const string profileImportModeExternalFIM = "profileImportModeExternalFIM";

	private const string profileImportModeADImport = "profileImportModeADImport";

	private const string profileImportModeFIM = "profileImportModeFIM";

	private const char charLcidBoundedSuffix = ']';

	private const string c_MySiteHostRestoreFromSspRestorePage = "MySiteHostRestoreFromSspRestorePage";

	private static Guid publishedLinksListId = new Guid("18b64474-6064-41e8-a685-972ab747bd32");

	private static Guid personalSiteLinksListId = new Guid("a308d88c-90b5-46fa-a076-0607f45705f7");

	private static Guid hybridPersonalSiteLinksListId = new Guid("24c4d88f-3964-4848-8f1c-08f2f82d40dc");

	private static Guid personalizationLinksListId = new Guid("36b872b4-0eee-44bb-9124-baa9caf07dfd");

	[Persisted]
	private int maxSynchronizationRunRetryCount = 3;

	[Persisted]
	private Microsoft.Office.Server.Administration.ProfileDatabase m_ProfileDatabase;

	[Persisted]
	private Microsoft.Office.Server.Administration.SynchronizationDatabase m_SynchronizationDatabase;

	[Persisted]
	private Microsoft.Office.Server.Administration.SocialDatabase m_SocialDatabase;

	[Persisted]
	private bool m_AutoProvisionMySiteHost;

	[Persisted]
	private int profileStoreLanguage;

	[Persisted]
	private int profileStoreCollationId = -1;

	[Persisted]
	private int daysWorthOfEventsToKeep = 7;

	[Persisted]
	private uint daysWorthOfActivityFeedsToKeep = checked((uint)TimeSpan.FromSeconds(1209600.0).Days);

	[Persisted]
	private ILMInstallStage ilmInstallStage;

	[Persisted]
	private int startPostImportProcessing;

	[Persisted]
	private int purgeNonimportedObjects;

	[Persisted]
	private string ilmMachineName = string.Empty;

	[Persisted]
	private string ilmUserName;

	[Persisted]
	private Guid ilmPasswordId;

	[Persisted]
	private bool isSyncDBInitialized;

	[Persisted]
	private int continousSyncRunInterval;

	[Persisted]
	private byte[] miisSyncDBEncryptionKey;

	[Persisted]
	private Guid guidProfileSyncInstanceId;

	[Persisted]
	internal bool isInitialDataPopulated;

	[Persisted]
	private bool isClaimProviderOverride;

	[Persisted]
	private bool isClaimProviderOverridden;

	[Persisted]
	private bool useOnlyPreferredDomainControllers;

	[Persisted]
	private Hashtable usersWithPermissionToFIM = new Hashtable();

	[Persisted]
	private int fimWebClientTimeOut = 300000;

	private SecurityIdentifier oldAppPoolAccount;

	[Persisted]
	internal bool SynchronizationRunStopping;

	[Persisted]
	private bool ignoreIsActiveFlag;

	[Persisted]
	private bool isUpscaleILMUsed;

	[Persisted]
	private bool isADImport = true;

	[Persisted]
	private bool isUsersOnlyILMImport;

	[Persisted]
	private bool isCrossForestADImport;

	[Persisted]
	private int m_activeDirectoryImportOUFilterExpirationDays = 7;

	[Persisted]
	private int m_activeDirectoryImportFailedRetryThreshold = 5;

	[Persisted]
	private int m_activeDirectoryImportFailedRetryCount;

	[Persisted]
	private SPEncryptedString m_ActiveDirectoryImportPassPhrase;

	[Persisted]
	private int m_activeDirectoryImportDefragIncrement = 10000000;

	[Persisted]
	private int m_activeDirectoryImportDefragThresholdInMilliseconds = 600000;

	[Persisted]
	private int m_activeDirectoryImportDcTimeoutInMinutes;

	[Persisted]
	private bool m_activeDirectoryImportClearFilteredUserCreationsFromRetries = true;

	[Persisted]
	private bool skipBDCImport;

	[Persisted]
	private int profileImportThreadCount;

	[Persisted]
	private bool yammerEnabled;

	[Persisted]
	private PersonalSitePagesRemoteStatus remotePersonalSitePages;

	[Persisted]
	private bool netBIOSDomainNamesEnabled;

	[Persisted]
	private int feedCacheTTLHours = 168;

	[Persisted]
	private int feedCacheLMTTTLDeltaHours = 168;

	[Persisted]
	private int feedCacheObjectCountLimit = 500;

	[Persisted]
	private int feedCacheRoomForGrowth = 200;

	[Persisted]
	private int feedCacheremoteFarmRepopulationIntervalMinutes = 60;

	[Persisted]
	private Guid secret = Guid.NewGuid();

	[Persisted]
	private int feedCacheLookupTimeoutMs = 500;

	[Persisted]
	private int feedCacheMaxPostLength = 10000;

	[Persisted]
	private int feedCacheMaxPostMentions = 6;

	[Persisted]
	private int feedCacheMaxPostTags = 6;

	[Persisted]
	private int feedCacheSPReqPerMention = 5;

	[Persisted]
	private bool feedCacheRefPostsAsync;

	[Persisted]
	private long dbCachePollFrequncy = 60L;

	[Persisted]
	private long dbCacheRetentionPeriod = 28800L;

	[Persisted]
	private int peopleFollowingLimit = 1000;

	[Persisted]
	private int documentsFollowingLimit = 500;

	[Persisted]
	private int sitesFollowingLimit = 500;

	[Persisted]
	private bool disableAddCommentWebService;

	[Persisted]
	private bool disableProfileCreationWebServicesForTenants;

	[Persisted]
	private int secTrimCacheMaxTTLMinutes = 1440;

	[Persisted]
	private int secTrimCacheNonAuthoritativeAccessTTLMinutes = 15;

	[Persisted]
	private int secTrimCacheThrottledTTLMinutes = 5;

	[Persisted]
	private int secTrimCacheMaxRetryCount = 5;

	[Persisted]
	private int secTrimCacheMaxNumberOfDataItems = 50;

	[Persisted]
	private bool secTrimCacheEnabled = true;

	[Persisted]
	private bool secTrimOptimizationsEnabled = true;

	[Persisted]
	private int secTrimMaxNumberOfSocialUrls = 24;

	[Persisted]
	private bool disableProfilePictureMigration = true;

	private Microsoft.Office.Server.UserProfiles.TenantManager tenantManager;

	private bool? m_ADImportFilterOutNewUnifiedGroups;

	private bool? m_ADImportProcessNewUnifiedGroupForFederatedDirectory;

	private bool? m_ADImportProcessChangedUnifiedGroupForFederatedDirectory;

	private int isSynchronizationRunningCachedTime = int.MaxValue;

	private bool isSynchronizationRunningCached;

	private Microsoft.Office.Server.Administration.ConfigPropertyItems m_ConfigPropertyItems;

	private Dictionary<int, int> langPackAppliedTenantCount = new Dictionary<int, int>();

	private static readonly TimeSpan CachedAdministrationACLExpiryDuration = TimeSpan.FromMinutes(5.0);

	private DateTime m_cachedAdministrationACLExpiry = DateTime.MinValue;

	private string m_serializedAdministratorAcl;

	public int MaxSynchronizationRunRetryCount
	{
		get
		{
			return maxSynchronizationRunRetryCount;
		}
		set
		{
			maxSynchronizationRunRetryCount = Math.Max(1, value);
		}
	}

	internal bool IsSyncDBInitialized
	{
		get
		{
			return isSyncDBInitialized;
		}
		set
		{
			isSyncDBInitialized = value;
		}
	}

	public int ContinousSyncRunInterval
	{
		get
		{
			return continousSyncRunInterval;
		}
		set
		{
			continousSyncRunInterval = value;
		}
	}

	internal byte[] MiisSyncDBEncryptionKey
	{
		get
		{
			return miisSyncDBEncryptionKey;
		}
		set
		{
			miisSyncDBEncryptionKey = value;
		}
	}

	public int FIMWebClientTimeOut
	{
		get
		{
			return fimWebClientTimeOut;
		}
		set
		{
			fimWebClientTimeOut = value;
		}
	}

	internal bool IgnoreIsActiveFlag
	{
		get
		{
			return ignoreIsActiveFlag;
		}
		set
		{
			ignoreIsActiveFlag = value;
		}
	}

	internal bool IsUpscaleILMUsed
	{
		get
		{
			return isUpscaleILMUsed;
		}
		set
		{
			isUpscaleILMUsed = value;
			isADImport = !value;
		}
	}

	public bool NoILMUsed
	{
		get
		{
			return isADImport;
		}
		set
		{
			isADImport = value;
			isUpscaleILMUsed = !value;
			if (value)
			{
				EnableActiveDirectoryImportJob();
				isUsersOnlyILMImport = false;
				SkipBDCImport = true;
				Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob job = GetJob<Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob>();
				if (job != null)
				{
					ULS.SendTraceTag(8775137u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Unsupported Profile Synchronization job was found.  Deleting it.");
					job.Delete();
				}
			}
			else
			{
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job2 = GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
				if (job2 != null)
				{
					job2.IsDisabled = true;
					job2.Update();
				}
			}
		}
	}

	public bool IsUsersOnlyILMImport
	{
		get
		{
			return isUsersOnlyILMImport;
		}
		set
		{
			isUsersOnlyILMImport = false;
		}
	}

	internal bool IsCrossForestADImport
	{
		get
		{
			return isCrossForestADImport;
		}
		set
		{
			isCrossForestADImport = value;
		}
	}

	public int ActiveDirectoryImportOUFilterExpirationDays
	{
		get
		{
			return m_activeDirectoryImportOUFilterExpirationDays;
		}
		set
		{
			m_activeDirectoryImportOUFilterExpirationDays = value;
		}
	}

	public int ActiveDirectoryImportFailedRetryThreshold
	{
		get
		{
			return m_activeDirectoryImportFailedRetryThreshold;
		}
		set
		{
			m_activeDirectoryImportFailedRetryThreshold = value;
		}
	}

	public int ActiveDirectoryImportFailedRetryCount
	{
		get
		{
			return m_activeDirectoryImportFailedRetryCount;
		}
		set
		{
			m_activeDirectoryImportFailedRetryCount = value;
		}
	}

	internal SPEncryptedString ActiveDirectoryImportPassPhrase => m_ActiveDirectoryImportPassPhrase;

	public int ActiveDirectoryImportDefragIncrement
	{
		get
		{
			return m_activeDirectoryImportDefragIncrement;
		}
		set
		{
			m_activeDirectoryImportDefragIncrement = value;
		}
	}

	public int ActiveDirectoryImportDefragThresholdInMilliseconds
	{
		get
		{
			return m_activeDirectoryImportDefragThresholdInMilliseconds;
		}
		set
		{
			m_activeDirectoryImportDefragThresholdInMilliseconds = value;
		}
	}

	public int ActiveDirectoryImportDcTimeoutInMinutes
	{
		get
		{
			if (m_activeDirectoryImportDcTimeoutInMinutes <= 0)
			{
				return 60;
			}
			return m_activeDirectoryImportDcTimeoutInMinutes;
		}
		set
		{
			if (value <= 0 || value > 1440)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_activeDirectoryImportDcTimeoutInMinutes = value;
		}
	}

	public bool ActiveDirectoryImportClearFilteredUserCreationsFromRetries
	{
		get
		{
			return m_activeDirectoryImportClearFilteredUserCreationsFromRetries;
		}
		set
		{
			m_activeDirectoryImportClearFilteredUserCreationsFromRetries = value;
		}
	}

	public bool SkipBDCImport
	{
		get
		{
			return skipBDCImport;
		}
		set
		{
			skipBDCImport = value;
		}
	}

	public int ProfileImportThreadCount
	{
		get
		{
			if (profileImportThreadCount <= 0)
			{
				return 4;
			}
			return profileImportThreadCount;
		}
		set
		{
			if (value <= 0 || value > 180)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			profileImportThreadCount = value;
		}
	}

	internal bool YammerEnabled
	{
		get
		{
			return yammerEnabled;
		}
		set
		{
			yammerEnabled = value;
		}
	}

	public PersonalSitePagesRemoteStatus RemotePersonalSitePages
	{
		get
		{
			return remotePersonalSitePages;
		}
		set
		{
			remotePersonalSitePages = value;
		}
	}

	public bool NetBIOSDomainNamesEnabled
	{
		get
		{
			return netBIOSDomainNamesEnabled;
		}
		set
		{
			netBIOSDomainNamesEnabled = value;
		}
	}

	public int FeedCacheTTLHours
	{
		get
		{
			return feedCacheTTLHours;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheTTLHours = value;
		}
	}

	public int FeedCacheLastModifiedTimeTtlDeltaHours
	{
		get
		{
			return feedCacheLMTTTLDeltaHours;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheLMTTTLDeltaHours = value;
		}
	}

	public int FeedCacheObjectCountLimit
	{
		get
		{
			return feedCacheObjectCountLimit;
		}
		set
		{
			if (value <= 0 || value <= FeedCacheRoomForGrowth)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheObjectCountLimit = value;
		}
	}

	public int FeedCacheRoomForGrowth
	{
		get
		{
			return feedCacheRoomForGrowth;
		}
		set
		{
			if (value <= 0 || value >= FeedCacheObjectCountLimit)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheRoomForGrowth = value;
		}
	}

	public int FeedCacheRemoteFarmRepopulationIntervalMinutes
	{
		get
		{
			return feedCacheremoteFarmRepopulationIntervalMinutes;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheremoteFarmRepopulationIntervalMinutes = value;
		}
	}

	public Guid Secret
	{
		get
		{
			return secret;
		}
		set
		{
			if (value == Guid.Empty)
			{
				throw new ArgumentNullException("value");
			}
			secret = value;
		}
	}

	public int FeedCacheLookupTimeoutMs
	{
		get
		{
			return feedCacheLookupTimeoutMs;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			feedCacheLookupTimeoutMs = value;
		}
	}

	public int FeedCacheMaxPostLength
	{
		get
		{
			return feedCacheMaxPostLength;
		}
		set
		{
			if (value < 32)
			{
				throw new ArgumentOutOfRangeException("FeedCacheMaxPostLength", string.Format(CultureInfo.InvariantCulture, "Range {0}-{1}", new object[2] { 32, 20000 }));
			}
			if (value > 20000)
			{
				throw new ArgumentOutOfRangeException("FeedCacheMaxPostLength", string.Format(CultureInfo.InvariantCulture, "Range {0}-{1}", new object[2] { 32, 20000 }));
			}
			feedCacheMaxPostLength = value;
		}
	}

	public int FeedCacheMaxPostMentions
	{
		get
		{
			return feedCacheMaxPostMentions;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentOutOfRangeException("value", "FeedCacheMaxPostMentions >= 0");
			}
			feedCacheMaxPostMentions = value;
		}
	}

	public int FeedCacheMaxPostTags
	{
		get
		{
			return feedCacheMaxPostTags;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentOutOfRangeException("value", "FeedCacheMaxPostTags >= 0");
			}
			feedCacheMaxPostTags = value;
		}
	}

	public int FeedCacheSPRequestsPerMention
	{
		get
		{
			return feedCacheSPReqPerMention;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentOutOfRangeException("value", "FeedCacheSPRequestsPerMention >= 0");
			}
			feedCacheSPReqPerMention = value;
		}
	}

	public bool FeedCacheRefPostsAsync
	{
		get
		{
			return feedCacheRefPostsAsync;
		}
		set
		{
			feedCacheRefPostsAsync = value;
		}
	}

	internal long DbCachePollFrequncy
	{
		get
		{
			if (dbCachePollFrequncy > 2147483)
			{
				dbCachePollFrequncy = 60L;
			}
			return dbCachePollFrequncy;
		}
		set
		{
			if (value > 0 && value < 2147483)
			{
				dbCachePollFrequncy = value;
			}
		}
	}

	internal long DbCacheRetentionPeriod
	{
		get
		{
			if (dbCacheRetentionPeriod > 2147483)
			{
				dbCacheRetentionPeriod = 28800L;
			}
			return dbCacheRetentionPeriod;
		}
		set
		{
			if (value > 0 && value < 2147483)
			{
				dbCacheRetentionPeriod = value;
			}
		}
	}

	internal bool IsInitialDataPopulated => isInitialDataPopulated;

	public int PeopleFollowingLimit
	{
		get
		{
			return peopleFollowingLimit;
		}
		set
		{
			peopleFollowingLimit = value;
		}
	}

	public int DocumentsFollowingLimit
	{
		get
		{
			return documentsFollowingLimit;
		}
		set
		{
			documentsFollowingLimit = value;
		}
	}

	public int SitesFollowingLimit
	{
		get
		{
			return sitesFollowingLimit;
		}
		set
		{
			sitesFollowingLimit = value;
		}
	}

	public bool DisableAddCommentWebService
	{
		get
		{
			return disableAddCommentWebService;
		}
		set
		{
			disableAddCommentWebService = value;
		}
	}

	public bool DisableProfileCreationWebServicesForTenants
	{
		get
		{
			return disableProfileCreationWebServicesForTenants;
		}
		set
		{
			disableProfileCreationWebServicesForTenants = value;
		}
	}

	public int SecTrimCacheMaxCacheTTLMinutes
	{
		get
		{
			return secTrimCacheMaxTTLMinutes;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimCacheMaxTTLMinutes = value;
		}
	}

	public int SecTrimCacheNonAuthoritativeAccessTTLMinutes
	{
		get
		{
			return secTrimCacheNonAuthoritativeAccessTTLMinutes;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimCacheNonAuthoritativeAccessTTLMinutes = value;
		}
	}

	public int SecTrimCacheThrottledTTLMinutes
	{
		get
		{
			return secTrimCacheThrottledTTLMinutes;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimCacheThrottledTTLMinutes = value;
		}
	}

	public int SecTrimCacheMaxRetryCount
	{
		get
		{
			return secTrimCacheMaxRetryCount;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimCacheMaxRetryCount = value;
		}
	}

	public int SecTrimCacheMaxNumberOfDataItems
	{
		get
		{
			return secTrimCacheMaxNumberOfDataItems;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimCacheMaxNumberOfDataItems = value;
		}
	}

	public bool SecTrimCacheEnabled
	{
		get
		{
			return secTrimCacheEnabled;
		}
		set
		{
			secTrimCacheEnabled = value;
		}
	}

	public bool SecTrimOptimizationsEnabled
	{
		get
		{
			return secTrimOptimizationsEnabled;
		}
		set
		{
			secTrimOptimizationsEnabled = value;
		}
	}

	public int SecTrimMaxNumberOfSocialUrls
	{
		get
		{
			return secTrimMaxNumberOfSocialUrls;
		}
		set
		{
			if (value <= 0)
			{
				throw new ArgumentException(string.Empty, "value");
			}
			secTrimMaxNumberOfSocialUrls = value;
		}
	}

	public bool DisableProfilePictureMigration
	{
		get
		{
			return disableProfilePictureMigration;
		}
		set
		{
			disableProfilePictureMigration = value;
		}
	}

	internal bool UseOnlyPreferredDomainControllers
	{
		get
		{
			return useOnlyPreferredDomainControllers;
		}
		set
		{
			useOnlyPreferredDomainControllers = value;
		}
	}

	internal bool? IsClaimProvider
	{
		get
		{
			if (!isClaimProviderOverridden)
			{
				return null;
			}
			return isClaimProviderOverride;
		}
		set
		{
			isClaimProviderOverridden = value.HasValue;
			isClaimProviderOverride = value.HasValue && value.Value;
		}
	}

	internal Microsoft.Office.Server.Administration.ProfileDatabase ProfileDatabase => m_ProfileDatabase;

	internal Microsoft.Office.Server.Administration.SynchronizationDatabase SynchronizationDatabase => m_SynchronizationDatabase;

	internal Microsoft.Office.Server.Administration.SocialDatabase SocialDatabase => m_SocialDatabase;

	internal Microsoft.Office.Server.UserProfiles.TenantManager TenantManager
	{
		get
		{
			if (tenantManager == null)
			{
				tenantManager = new Microsoft.Office.Server.UserProfiles.TenantManager(this);
			}
			return tenantManager;
		}
	}

	internal bool AutoProvisionMySiteHost
	{
		get
		{
			return m_AutoProvisionMySiteHost;
		}
		set
		{
			m_AutoProvisionMySiteHost = value;
		}
	}

	internal int StartPostImportProcessing
	{
		get
		{
			return startPostImportProcessing;
		}
		set
		{
			startPostImportProcessing = value;
		}
	}

	internal int PurgeNonimportedObjects
	{
		get
		{
			return purgeNonimportedObjects;
		}
		set
		{
			purgeNonimportedObjects = value;
		}
	}

	public bool ADImportFilterOutNewUnifiedGroups
	{
		get
		{
			if (!m_ADImportFilterOutNewUnifiedGroups.HasValue)
			{
				m_ADImportFilterOutNewUnifiedGroups = IsFlightEnabled(ExpFeatureId.ADImportFilterOutNewUnifiedGroups);
				ULS.SendTraceTag(4855764u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Initialized ADImportFilterOutNewUnifiedGroups to {0}", m_ADImportFilterOutNewUnifiedGroups);
			}
			return m_ADImportFilterOutNewUnifiedGroups.Value;
		}
	}

	public bool ADImportProcessNewUnifiedGroupForFederatedDirectory
	{
		get
		{
			if (!m_ADImportProcessNewUnifiedGroupForFederatedDirectory.HasValue)
			{
				m_ADImportProcessNewUnifiedGroupForFederatedDirectory = IsFlightEnabled(ExpFeatureId.ADImportProcessNewUnifiedGroupForFederatedDirectory);
				ULS.SendTraceTag(4855766u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Initialized ADImportProcessNewUnifiedGroupForFederatedDirectory to {0}", m_ADImportProcessNewUnifiedGroupForFederatedDirectory);
			}
			return m_ADImportProcessNewUnifiedGroupForFederatedDirectory.Value;
		}
	}

	public bool ADImportProcessChangedUnifiedGroupForFederatedDirectory
	{
		get
		{
			if (!m_ADImportProcessChangedUnifiedGroupForFederatedDirectory.HasValue)
			{
				m_ADImportProcessChangedUnifiedGroupForFederatedDirectory = IsFlightEnabled(ExpFeatureId.ADImportProcessChangedUnifiedGroupForFederatedDirectory);
				ULS.SendTraceTag(4855768u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Initialized ADImportProcessChangedUnifiedGroupForFederatedDirectory to {0}", m_ADImportProcessChangedUnifiedGroupForFederatedDirectory);
			}
			return m_ADImportProcessChangedUnifiedGroupForFederatedDirectory.Value;
		}
	}

	internal bool IsIlmFullyConfigured => ilmInstallStage == ILMInstallStage.Complete;

	public bool IsSynchronizationRunning
	{
		get
		{
			int num = (SynchronizationRunStopping ? 500 : 5000);
			int tickCount = Environment.TickCount;
			if (checked(tickCount < isSynchronizationRunningCachedTime || isSynchronizationRunningCachedTime > int.MaxValue - num || isSynchronizationRunningCachedTime + num < tickCount))
			{
				if (!NoILMUsed)
				{
					isSynchronizationRunningCached = false;
					return false;
				}
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
				isSynchronizationRunningCached = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob.IsTimerJobRunning(job);
				isSynchronizationRunningCachedTime = Environment.TickCount;
			}
			return isSynchronizationRunningCached;
		}
	}

	internal List<Guid> PartitionIDs => new List<Guid>(GetPartitionPropertiesCache().GetPartitionIds());

	internal SecurityIdentifier OldAppPoolAccount
	{
		get
		{
			return oldAppPoolAccount;
		}
		set
		{
			oldAppPoolAccount = value;
		}
	}

	internal Microsoft.Office.Server.Administration.ConfigPropertyItems ConfigPropertyItems
	{
		get
		{
			RefreshConfigPropertyItems();
			return m_ConfigPropertyItems;
		}
	}

	internal int DaysWorthOfEventsToKeep
	{
		get
		{
			return daysWorthOfEventsToKeep;
		}
		set
		{
			daysWorthOfEventsToKeep = value;
		}
	}

	public uint DaysWorthOfActivityFeedsToKeep
	{
		get
		{
			return daysWorthOfActivityFeedsToKeep;
		}
		set
		{
			daysWorthOfActivityFeedsToKeep = value;
		}
	}

	internal string ILMMachineName
	{
		get
		{
			return ilmMachineName;
		}
		set
		{
			ilmMachineName = string.Empty;
		}
	}

	internal string ILMUserName
	{
		get
		{
			return ilmUserName;
		}
		set
		{
			ilmUserName = value;
		}
	}

	internal SPEncryptedString ILMPassword => (SPEncryptedString)base.Farm.GetObject(ilmPasswordId);

	internal Guid SyncServiceInstanceId
	{
		get
		{
			return guidProfileSyncInstanceId;
		}
		set
		{
			guidProfileSyncInstanceId = value;
		}
	}

	internal int PerfmonInstanceHandle => -1;

	internal static string MySiteEmailFontStyle => "font-family:calibri;font-size:1em;";

	private bool DatabasesAllUseSqlAuth
	{
		get
		{
			if (ProfileDatabase.Username != null && SocialDatabase.Username != null)
			{
				return null != SynchronizationDatabase.Username;
			}
			return false;
		}
	}

	internal new bool WasCreated => base.WasCreated;

	public override SPAdministrationLink ManageLink
	{
		get
		{
			string text = "/" + SPUtility.ContextLayoutsFolder + "/ManageUserProfileServiceApplication.aspx?";
			string url = text + SPHttpUtility.UrlKeyValueEncode("ApplicationID", base.Id.ToString());
			return new SPAdministrationLink(url);
		}
	}

	public override SPAdministrationLink PropertiesLink
	{
		get
		{
			string text = "/_admin/NewProfileServiceApplicationSettings.aspx?scenarioid=CreateNewProfileServiceApplication&";
			string url = text + SPHttpUtility.UrlKeyValueEncode("ApplicationID", base.Id.ToString());
			return new SPAdministrationLink(url);
		}
	}

	protected override string InstallPath => Path.Combine(SetupUtility.InstallLocation, "WebServices\\Profile");

	protected override string VirtualPath => "ProfileService.svc";

	public override Guid ApplicationClassId => new Guid("E12223EB-F793-4e73-9F5B-3BFCC06ED092");

	public override Version ApplicationVersion => new Version(FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion);

	protected override string DefaultEndpointName => "http";

	public new SPObjectStatus Status
	{
		get
		{
			if (base.Status != SPObjectStatus.Online)
			{
				return base.Status;
			}
			if (ProfileDatabase.Status != SPObjectStatus.Online)
			{
				return ProfileDatabase.Status;
			}
			if (SynchronizationDatabase.Status != SPObjectStatus.Online)
			{
				return SynchronizationDatabase.Status;
			}
			if (SocialDatabase.Status != SPObjectStatus.Online)
			{
				return SocialDatabase.Status;
			}
			return base.Status;
		}
		set
		{
			base.Status = value;
		}
	}

	protected override SPNamedCentralAdministrationRights[] AdministrationAccessRights
	{
		get
		{
			List<SPNamedCentralAdministrationRights> list = new List<SPNamedCentralAdministrationRights>(new SPNamedCentralAdministrationRights[6]
			{
				SPNamedCentralAdministrationRights.FullControl,
				new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_ManageProfiles), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles)),
				new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_ManageAudiences), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageAudiences)),
				new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_ManagePermissions), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManagePermissions)),
				new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_CrawlPeopleData), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.CrawlPeopleData)),
				new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_ManageSocialData), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData))
			});
			if (SPServiceApplicationUtilities.GetPartitionOptions(this) != SPPartitionOptions.UnPartitioned)
			{
				list.Add(new SPNamedCentralAdministrationRights(StringResourceManager.GetString(LocStringId.UserProfileAdminRights_ManageTenants), GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants)));
			}
			return list.ToArray();
		}
	}

	internal static Guid PublishedLinksListId => publishedLinksListId;

	internal static Guid PersonalSiteLinksListId => personalSiteLinksListId;

	internal static Guid HybridPersonalSiteLinksListId => hybridPersonalSiteLinksListId;

	internal static Guid PersonalizationLinksListId => personalizationLinksListId;

	internal int InstalledDefaultLanguage => profileStoreLanguage;

	internal int DefaultCollationId => profileStoreCollationId;

	private IEnumerable<Microsoft.Office.Server.Administration.UserProfileApplicationJob> JobDefinitions
	{
		get
		{
			foreach (SPJobDefinition jobDefinition in Microsoft.Office.Server.Administration.UserProfileApplicationJob.ParentService.JobDefinitions)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationJob job = jobDefinition as Microsoft.Office.Server.Administration.UserProfileApplicationJob;
				if (job != null && job.UserProfileApplicationId == base.Id)
				{
					yield return job;
				}
			}
		}
	}

	public override string DisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(base.Name))
			{
				return base.Name;
			}
			return StringResourceManager.GetString("UserProfileApplication");
		}
	}

	public override string TypeName => StringResourceManager.GetString("UserProfileApplicationTypeName");

	internal string ChangeJobSchedule
	{
		get
		{
			Microsoft.Office.Server.UserProfiles.UserProfileChangeJob job = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileChangeJob>();
			if (job == null)
			{
				return "";
			}
			return job.Schedule.ToString();
		}
	}

	internal static Version ProfileServiceVersion
	{
		get
		{
			Type typeFromHandle = typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSequence);
			object[] customAttributes = typeFromHandle.GetCustomAttributes(typeof(TargetSchemaVersionAttribute), inherit: false);
			if (customAttributes == null || customAttributes.Length != 1)
			{
				throw new UserProfileException("Error retrieving [TargetSchemaVersion] attribute for class [" + typeFromHandle.FullName + "].");
			}
			return (customAttributes[0] as TargetSchemaVersionAttribute).TargetSchemaVersion;
		}
	}

	internal static Version ProfileServiceBackwardsCompatibleVersion
	{
		get
		{
			Type typeFromHandle = typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSequence);
			object[] customAttributes = typeFromHandle.GetCustomAttributes(typeof(BackwardsCompatibleSchemaVersionAttribute), inherit: false);
			if (customAttributes == null || customAttributes.Length != 1)
			{
				throw new UserProfileException("Error retrieving [BackwardsCompatibleSchemaVersion] attribute for class [" + typeFromHandle.FullName + "].");
			}
			return (customAttributes[0] as BackwardsCompatibleSchemaVersionAttribute).BackwardsCompatibleSchemaVersion;
		}
	}

	internal static Version SocialServiceVersion
	{
		get
		{
			Type typeFromHandle = typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseSequence);
			object[] customAttributes = typeFromHandle.GetCustomAttributes(typeof(TargetSchemaVersionAttribute), inherit: false);
			if (customAttributes == null || customAttributes.Length != 1)
			{
				throw new UserProfileException("Error retrieving [TargetSchemaVersion] attribute for class [" + typeFromHandle.FullName + "].");
			}
			return (customAttributes[0] as TargetSchemaVersionAttribute).TargetSchemaVersion;
		}
	}

	internal static Version SocialServiceBackwardsCompatibleVersion
	{
		get
		{
			Type typeFromHandle = typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseSequence);
			object[] customAttributes = typeFromHandle.GetCustomAttributes(typeof(BackwardsCompatibleSchemaVersionAttribute), inherit: false);
			if (customAttributes == null || customAttributes.Length != 1)
			{
				throw new UserProfileException("Error retrieving [BackwardsCompatibleSchemaVersion] attribute for class [" + typeFromHandle.FullName + "].");
			}
			return (customAttributes[0] as BackwardsCompatibleSchemaVersionAttribute).BackwardsCompatibleSchemaVersion;
		}
	}

	private string SerializedAdministratorAcl
	{
		get
		{
			if (m_cachedAdministrationACLExpiry < DateTime.UtcNow)
			{
				SPAcl<SPCentralAdministrationRights> sPAcl = base.GetAdministrationAccessControl().ToAcl();
				SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights> sPAcl2 = new SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights>();
				foreach (SPAce<SPCentralAdministrationRights> item in sPAcl)
				{
					string text = "";
					try
					{
						text = item.PrincipalName;
						sPAcl2.Add(text, (Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights)item.GrantRightsMask, (Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights)item.DenyRightsMask);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1731688824u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application: Could not resolve account '{0}' in administrator ACL: {1}", text, ex.Message);
					}
				}
				SPAclFormatter sPAclFormatter = new SPAclFormatter();
				m_serializedAdministratorAcl = sPAclFormatter.Serialize(sPAcl2);
				m_cachedAdministrationACLExpiry = DateTime.UtcNow.Add(CachedAdministrationACLExpiryDuration);
			}
			return m_serializedAdministratorAcl;
		}
	}

	private void PopulateActiveDirectoryImportPassPhrase()
	{
		if (m_ActiveDirectoryImportPassPhrase == null)
		{
			m_ActiveDirectoryImportPassPhrase = new SPEncryptedString(null, this);
			m_ActiveDirectoryImportPassPhrase.UpdateSecureStringValue(SPSecureString.FromString(Guid.NewGuid().ToString("D")));
		}
	}

	public void RegisterMicroblogUsageProvider()
	{
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider.RegisterUsageDefinition(this);
	}

	public void UnregisterMicroblogUsageProvider()
	{
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider.UnregisterUsageDefinition(this);
	}

	internal SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string dbSchema, out bool isDefaultSchema)
	{
		return GetPartitionPropertiesCache().GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
	}

	internal SqlSession GetProfileDatabaseSqlSessionForNewTenant(Guid partitionId, out string schemaName)
	{
		return GetPartitionPropertiesCache().GetProfileDatabaseSqlSessionForNewTenant(partitionId, out schemaName);
	}

	internal SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string dbSchema)
	{
		bool isDefaultSchema;
		return GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
	}

	internal SqlSession GetProfileDatabaseSqlSession(out string dbSchema)
	{
		return GetProfileDatabaseSqlSession(Guid.Empty, out dbSchema);
	}

	internal IEnumerable<Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair> GetProfileDatabaseSqlSessions()
	{
		return GetPartitionPropertiesCache().GetProfileDatabaseSqlSessions();
	}

	internal static bool IsFlightEnabled(ExpFeatureId featureId)
	{
		bool flag = false;
		try
		{
			flag = DarkDeploymentUtility.IsFeatureEnabled(featureId, null, Guid.Empty);
			ULS.SendTraceTag(4855770u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0} flight is enabled : {1}", featureId, flag);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4855771u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Check for {0} flight failed. Exception: {1}", featureId, ex);
		}
		return flag;
	}

	public string GetProfileImportClientMode()
	{
		if (IsUpscaleILMUsed)
		{
			return "profileImportModeExternalFIM";
		}
		return "profileImportModeADImport";
	}

	private void RefreshConfigPropertyItems()
	{
		if (m_ConfigPropertyItems == null)
		{
			m_ConfigPropertyItems = new Microsoft.Office.Server.Administration.ConfigPropertyItems();
		}
		m_ConfigPropertyItems.RefreshValues(GetProfileDatabaseSqlSession(out var _));
	}

	private Microsoft.Office.Server.Administration.PartitionPropertiesCache GetPartitionPropertiesCache()
	{
		Microsoft.Office.Server.Administration.PartitionPropertiesCache partitionPropertiesCache = Microsoft.Office.Server.Administration.PartitionPropertiesCache.GetPartitionPropertiesCache(this);
		if (partitionPropertiesCache == null)
		{
			ULS.SendTraceTag(8245517u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache is null");
			throw new UserProfileApplicationNotAvailableException("PartitionPropertiesCache is null");
		}
		return partitionPropertiesCache;
	}

	private Microsoft.Office.Server.Administration.PartitionProperties GetPartitionProperties(Guid partitionID)
	{
		return GetPartitionPropertiesCache().GetPartitionProperties(partitionID);
	}

	private Microsoft.Office.Server.Administration.PartitionProperties GetPartitionProperties(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetPartitionProperties(partitionID);
	}

	internal void ClearPartitionProperties(Guid partitionID)
	{
		GetPartitionPropertiesCache().ClearPartitionProperties(partitionID);
	}

	internal bool TryGetPartitionIDFromSynchronizationOU(string synchronizationOU, out Guid partitionId)
	{
		return GetPartitionPropertiesCache().TryGetPartitionPropertiesForSynchOU(synchronizationOU, out partitionId);
	}

	private string GetLangPacksApplied(string connectionString)
	{
		return GetPartitionPropertiesCache().GetLangPacksApplied(connectionString);
	}

	private void SetLangPacksApplied(string connection, string langPacksApplied)
	{
		try
		{
			GetPartitionPropertiesCache().SetLangPacksApplied(connection, langPacksApplied);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 3906)
			{
				ULS.SendTraceTag(3019031u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Fail to change applied language packs {0} for partition {1} because database is ReadOnly.", langPacksApplied, SPServiceApplicationUtilities.DefaultPartitionId.ToString());
				return;
			}
			throw;
		}
	}

	public override void SetAccessControl(SPIisWebServiceApplicationSecurity security)
	{
		if (security == null)
		{
			throw new ArgumentNullException("security");
		}
		base.SetAccessControl(security);
		foreach (SPAclAccessRule<SPIisWebServiceApplicationRights> accessRule in security.GetAccessRules())
		{
			if (SPClaimProviderManager.IsEncodedClaim(accessRule.Name))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accessRule.Name);
				if (sPClaim != null)
				{
					if (SPClaimTypes.Equals(sPClaim.ClaimType, SPClaimTypes.UserLogonName) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, sPClaim.OriginalIssuer))
					{
						SecurityIdentifier securityIdentifierFromClaim = SPActiveDirectoryClaimProvider.GetSecurityIdentifierFromClaim(sPClaim);
						EnsureDatabaseAccess(securityIdentifierFromClaim);
					}
					else if (!DatabasesAllUseSqlAuth)
					{
						throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileAppConnectionRequiresDomainCreds"));
					}
				}
			}
			else
			{
				NTAccount nTAccount = new NTAccount(accessRule.Name);
				SecurityIdentifier sid = (SecurityIdentifier)nTAccount.Translate(typeof(SecurityIdentifier));
				EnsureDatabaseAccess(sid);
			}
		}
	}

	public override SPIisWebServiceApplicationSecurity GetAccessControl()
	{
		SPIisWebServiceApplicationSecurity accessControl = base.GetAccessControl();
		if (DatabasesAllUseSqlAuth)
		{
			return accessControl;
		}
		List<SPAclAccessRule<SPIisWebServiceApplicationRights>> list = new List<SPAclAccessRule<SPIisWebServiceApplicationRights>>();
		foreach (SPAclAccessRule<SPIisWebServiceApplicationRights> accessRule in accessControl.GetAccessRules())
		{
			if (SPClaimProviderManager.IsEncodedClaim(accessRule.Name))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accessRule.Name);
				if (sPClaim != null && (!SPClaimTypes.Equals(sPClaim.ClaimType, SPClaimTypes.UserLogonName) || !SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, sPClaim.OriginalIssuer)))
				{
					list.Add(accessRule);
				}
			}
		}
		foreach (SPAclAccessRule<SPIisWebServiceApplicationRights> item in list)
		{
			accessControl.RemoveAccessRule(item);
		}
		return accessControl;
	}

	public override void SetAdministrationAccessControl(SPCentralAdministrationSecurity security)
	{
		base.SetAdministrationAccessControl(security);
	}

	private void RemoveMembershipOfOldAppPoolAccount()
	{
		SecurityIdentifier securityIdentifier = OldAppPoolAccount;
		if (null != securityIdentifier)
		{
			ProfileDatabase.RevokeApplicationAccess(securityIdentifier, "SPDataAccess");
			SynchronizationDatabase.RevokeApplicationAccess(securityIdentifier);
			SocialDatabase.RevokeApplicationAccess(securityIdentifier, "SPDataAccess");
		}
	}

	private void EnsureDatabaseAccess(SecurityIdentifier sid)
	{
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		ProfileDatabase.EnsureApplicationAccess(sid, "SPDataAccess");
		SynchronizationDatabase.EnsureApplicationAccess(sid);
		SocialDatabase.EnsureApplicationAccess(sid, "SPDataAccess");
	}

	private void EnsureAccess(SPProcessIdentity identity)
	{
		if (null == identity)
		{
			throw new ArgumentNullException("identity");
		}
		SecurityIdentifier currentSecurityIdentifier = identity.CurrentSecurityIdentifier;
		if (currentSecurityIdentifier != null)
		{
			EnsureAccess(currentSecurityIdentifier);
		}
	}

	private void EnsureAccess(SecurityIdentifier sid)
	{
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		SPIisWebServiceApplicationSecurity accessControl = GetAccessControl();
		string value = sid.Translate(typeof(NTAccount)).Value;
		SPClaim claim = SPClaimProviderManager.Local.ConvertIdentifierToClaim(value, SPIdentifierTypes.WindowsSamAccountName);
		SPAcl<SPIisWebServiceApplicationRights> sPAcl = accessControl.ToAcl();
		SPAce<SPIisWebServiceApplicationRights> sPAce = sPAcl[SPClaimProviderManager.Local.EncodeClaim(claim)];
		if (sPAce == null || sPAce.GrantRightsMask != SPIisWebServiceApplicationRights.FullControl)
		{
			accessControl.SetAccessRule(new SPAclAccessRule<SPIisWebServiceApplicationRights>(claim, SPIisWebServiceApplicationRights.FullControl));
			SetAccessControl(accessControl);
		}
	}

	protected override bool MigrateUserAccount(Guid subscriptionId, string oldPrincipalName, string newPrincipalName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		bool result = false;
		if (Microsoft.Office.Server.Administration.AccountMigrationManager.MigrateAccount(subscriptionId, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this), oldPrincipalName, newPrincipalName, allowedOldBinaryIds, newBinaryId))
		{
			result = true;
		}
		if (MigrateUserAclAccount(subscriptionId, oldPrincipalName, newPrincipalName, allowedOldBinaryIds))
		{
			result = true;
		}
		if (base.MigrateUserAccount(subscriptionId, oldPrincipalName, newPrincipalName, allowedOldBinaryIds, newBinaryId))
		{
			result = true;
		}
		ClearProxyCaches(subscriptionId);
		return result;
	}

	protected override bool MigrateGroupAccount(Guid subscriptionId, string oldPrincipalName, string newPrincipalName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		bool result = false;
		if (Microsoft.Office.Server.Administration.AccountMigrationManager.MigrateGroupAccount(subscriptionId, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this), oldPrincipalName, newPrincipalName, allowedOldBinaryIds, newBinaryId))
		{
			result = true;
		}
		if (MigrateUserAclAccount(subscriptionId, oldPrincipalName, newPrincipalName, allowedOldBinaryIds))
		{
			result = true;
		}
		if (base.MigrateGroupAccount(subscriptionId, oldPrincipalName, newPrincipalName, allowedOldBinaryIds, newBinaryId))
		{
			result = true;
		}
		ClearProxyCaches(subscriptionId);
		return result;
	}

	private bool MigrateUserAclAccount(Guid subscriptionId, string oldPrincipalName, string newPrincipalName, IEnumerable<byte[]> allowedOldBinaryIds)
	{
		bool result = false;
		IEnumerable<Guid> enumerable = ((!(subscriptionId != Guid.Empty)) ? ((IEnumerable<Guid>)PartitionIDs) : ((IEnumerable<Guid>)new Guid[1] { subscriptionId }));
		foreach (Guid item in enumerable)
		{
			SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> userAcl = GetUserAcl(item);
			if (userAcl.MigrateUserAccount(oldPrincipalName, newPrincipalName, allowedOldBinaryIds))
			{
				SetUserAcl(item, userAcl);
				result = true;
			}
		}
		return result;
	}

	private void ClearProxyCaches(Guid subscriptionId)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this);
		if (proxy != null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(proxy, subscriptionId);
		}
	}

	public void MigrateFormsLegacyUsersToFormsClaims()
	{
		Microsoft.Office.Server.Administration.MigrateFormsLegacyToFormsClaims.MigrateFormsLegacyUsersToFormsClaims(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this));
	}

	public UserProfileApplication()
	{
	}

	private UserProfileApplication(string name, Microsoft.Office.Server.Administration.UserProfileService service, SPIisWebServiceApplicationPool appPool, Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase, Microsoft.Office.Server.Administration.SynchronizationDatabase synchronizationDatabase, Microsoft.Office.Server.Administration.SocialDatabase socialDatabase, SPPartitionOptions partitionOptions, SPServer ilmMachine)
		: base(name, service, appPool)
	{
		if (null == profileDatabase)
		{
			throw new ArgumentNullException("profileDatabase");
		}
		if (null == synchronizationDatabase)
		{
			throw new ArgumentNullException("synchronizationDatabase");
		}
		if (synchronizationDatabase.Name.CompareTo(Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(synchronizationDatabase.Name))) != 0)
		{
			throw new NotSupportedException(StringResourceManager.GetString("InvalidSynchronizationDatabase"));
		}
		if (null == socialDatabase)
		{
			throw new ArgumentNullException("socialDatabase");
		}
		SPServiceApplicationUtilities.SetPartitionOptions(this, partitionOptions);
		m_ProfileDatabase = profileDatabase;
		m_SynchronizationDatabase = synchronizationDatabase;
		m_SocialDatabase = socialDatabase;
		if (!NoILMUsed && !IsUpscaleILMUsed)
		{
			NoILMUsed = true;
		}
		Status = SPObjectStatus.Provisioning;
	}

	public static Microsoft.Office.Server.Administration.UserProfileApplication Create(string name, Microsoft.Office.Server.Administration.UserProfileService service, SPIisWebServiceApplicationPool appPool, SPDatabaseParameters profileDatabaseParameters, SPDatabaseParameters synchronizationDatabaseParameters, SPDatabaseParameters socialDatabaseParameters, SPPartitionOptions partitionOptions)
	{
		return Create(name, service, appPool, profileDatabaseParameters, synchronizationDatabaseParameters, socialDatabaseParameters, partitionOptions, null);
	}

	public static Microsoft.Office.Server.Administration.UserProfileApplication Create(string name, Microsoft.Office.Server.Administration.UserProfileService service, SPIisWebServiceApplicationPool appPool, SPDatabaseParameters profileDatabaseParameters, SPDatabaseParameters synchronizationDatabaseParameters, SPDatabaseParameters socialDatabaseParameters, SPPartitionOptions partitionOptions, SPServer ilmMachine)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (null == service)
		{
			throw new ArgumentNullException("service");
		}
		if (null == appPool)
		{
			throw new ArgumentNullException("appPool");
		}
		if (profileDatabaseParameters == null)
		{
			throw new ArgumentNullException("profileDatabaseParameters");
		}
		if (synchronizationDatabaseParameters == null)
		{
			throw new ArgumentNullException("synchronizationDatabaseParameters");
		}
		if (socialDatabaseParameters == null)
		{
			throw new ArgumentNullException("socialDatabaseParameters");
		}
		Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = new Microsoft.Office.Server.Administration.ProfileDatabase(profileDatabaseParameters);
		Microsoft.Office.Server.Administration.SynchronizationDatabase synchronizationDatabase = new Microsoft.Office.Server.Administration.SynchronizationDatabase(synchronizationDatabaseParameters);
		Microsoft.Office.Server.Administration.SocialDatabase socialDatabase = new Microsoft.Office.Server.Administration.SocialDatabase(socialDatabaseParameters);
		return new Microsoft.Office.Server.Administration.UserProfileApplication(name, service, appPool, profileDatabase, synchronizationDatabase, socialDatabase, partitionOptions, ilmMachine);
	}

	internal void SetPersistedV12Properties(IDictionary<string, object> properties)
	{
		ULS.SendTraceTag(942762600u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application: Begin applying persisted properties from v12 shared application");
		if (properties["profileStoreLanguage"] != null)
		{
			profileStoreLanguage = (int)properties["profileStoreLanguage"];
		}
		if (properties["profileStoreCollationId"] != null)
		{
			profileStoreCollationId = (int)properties["profileStoreCollationId"];
		}
		if (properties["daysWorthOfEventsToKeep"] != null)
		{
			daysWorthOfEventsToKeep = (int)properties["daysWorthOfEventsToKeep"];
		}
		ULS.SendTraceTag(942762601u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application: Finished applying persisted properties from v12 shared application");
	}

	protected override void OnDependentProcessIdentityChanged()
	{
		if (Status == SPObjectStatus.Online)
		{
			GiveAccessToDependentProcesses();
		}
		base.OnDependentProcessIdentityChanged();
	}

	private void GiveAccessToDependentProcesses()
	{
		SPIisWebServiceApplicationSecurity accessControl = GetAccessControl();
		SPAcl<SPIisWebServiceApplicationRights> sPAcl = accessControl.ToAcl();
		bool flag = false;
		foreach (SecurityIdentifier dependentProcessIdentity in GetDependentProcessIdentities())
		{
			string value = dependentProcessIdentity.Translate(typeof(NTAccount)).Value;
			SPClaim claim = SPClaimProviderManager.Local.ConvertIdentifierToClaim(value, SPIdentifierTypes.WindowsSamAccountName);
			SPAce<SPIisWebServiceApplicationRights> sPAce = sPAcl[SPClaimProviderManager.Local.EncodeClaim(claim)];
			if (sPAce == null || sPAce.GrantRightsMask != SPIisWebServiceApplicationRights.FullControl)
			{
				accessControl.SetAccessRule(new SPAclAccessRule<SPIisWebServiceApplicationRights>(claim, SPIisWebServiceApplicationRights.FullControl));
				flag = true;
			}
		}
		if (flag)
		{
			SetAccessControl(accessControl);
		}
	}

	protected override void OnProcessIdentityChanged(SecurityIdentifier processSecurityIdentifier)
	{
		if (OldAppPoolAccount != null)
		{
			RemoveMembershipOfOldAppPoolAccount();
			OldAppPoolAccount = null;
		}
		EnsureDatabaseAccess(processSecurityIdentifier);
		base.OnProcessIdentityChanged(processSecurityIdentifier);
	}

	public override void Provision()
	{
		if (SPObjectStatus.Provisioning != base.Status)
		{
			Status = SPObjectStatus.Provisioning;
			Update();
		}
		ProfileDatabase.Provision();
		SynchronizationDatabase.Provision();
		if (SynchronizationDatabase.UpgradedDB.HasValue)
		{
			IsSyncDBInitialized = SynchronizationDatabase.UpgradedDB.Value;
		}
		SocialDatabase.Provision();
		EnsureDatabaseAccess(ApplicationPool.ProcessAccount.SecurityIdentifier);
		EnsureSecurityTokenServiceAccess();
		Install();
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider.RegisterUsageDefinition(this);
		base.Provision();
		GiveAccessToDependentProcesses();
		Status = SPObjectStatus.Online;
		try
		{
			Update();
		}
		catch (SPUpdatedConcurrencyException)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.Service.Applications[base.Id] as Microsoft.Office.Server.Administration.UserProfileApplication;
			if (userProfileApplication == null)
			{
				throw;
			}
			userProfileApplication.Status = SPObjectStatus.Online;
			userProfileApplication.Update();
		}
		ValidateDatabases();
	}

	private void EnsureSecurityTokenServiceAccess()
	{
		if (SPServerRole.SingleServer == SPServer.LocalServerRole)
		{
			ULS.SendTraceTag(7905423u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			EnsureAccess(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null));
		}
	}

	public override void Unprovision(bool deleteData)
	{
		if (SPObjectStatus.Unprovisioning != base.Status)
		{
			Status = SPObjectStatus.Unprovisioning;
			Update();
		}
		ResetSynchronizationMachine();
		base.Unprovision(deleteData);
		Uninstall();
		if (deleteData)
		{
			SocialDatabase.Unprovision();
			SynchronizationDatabase.Unprovision();
			ProfileDatabase.Unprovision();
		}
		Status = SPObjectStatus.Disabled;
		try
		{
			Update();
		}
		catch (SPUpdatedConcurrencyException)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.Service.Applications[base.Id] as Microsoft.Office.Server.Administration.UserProfileApplication;
			if (userProfileApplication == null)
			{
				throw;
			}
			userProfileApplication.Status = SPObjectStatus.Disabled;
			userProfileApplication.Update();
		}
	}

	public override void Delete()
	{
		base.Delete();
		if (SocialDatabase != null)
		{
			SocialDatabase.Delete();
		}
		if (SynchronizationDatabase != null)
		{
			SynchronizationDatabase.Delete();
		}
		if (ProfileDatabase != null)
		{
			ProfileDatabase.Delete();
		}
	}

	internal void Update(string name, SPIisWebServiceApplicationPool appPool, string syncMachineName, SPDatabaseParameters profileDatabaseParameters, SPDatabaseParameters synchronizationDatabaseParameters, SPDatabaseParameters socialDatabaseParameters)
	{
		base.Name = name;
		OldAppPoolAccount = ApplicationPool.ProcessAccount.SecurityIdentifier;
		ApplicationPool = appPool;
		string databaseConnectionString = ProfileDatabase.DatabaseConnectionString;
		string databaseConnectionString2 = SocialDatabase.DatabaseConnectionString;
		if (profileDatabaseParameters != null)
		{
			UpdateDatabaseAuth(m_ProfileDatabase, profileDatabaseParameters);
		}
		if (synchronizationDatabaseParameters != null)
		{
			UpdateDatabaseAuth(m_SynchronizationDatabase, synchronizationDatabaseParameters);
		}
		if (socialDatabaseParameters != null)
		{
			UpdateDatabaseAuth(m_SocialDatabase, socialDatabaseParameters);
		}
		Update();
		ClearPartitionProperties(Guid.Empty);
		if (string.Compare(ProfileDatabase.DatabaseConnectionString, databaseConnectionString, StringComparison.Ordinal) != 0 || string.Compare(SocialDatabase.DatabaseConnectionString, databaseConnectionString2, StringComparison.Ordinal) != 0)
		{
			Microsoft.Office.Server.Administration.UserProfileServiceProxy.ClearDataCache();
		}
	}

	private static void UpdateDatabaseAuth(SPDatabase db, SPDatabaseParameters parameters)
	{
		db.Username = parameters.Username;
		db.Password = parameters.Password;
		if (!string.IsNullOrEmpty(parameters.FailoverPartner) && (db.FailoverServiceInstance == null || !db.FailoverServiceInstance.Name.Equals(parameters.FailoverPartner)))
		{
			db.AddFailoverServiceInstance(parameters.FailoverPartner);
		}
		db.Update();
	}

	public override void Update()
	{
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		try
		{
			if (ProfileDatabase != null && !ProfileDatabase.WasCreated)
			{
				ProfileDatabase.Update();
				flag = true;
			}
			if (SynchronizationDatabase != null && !SynchronizationDatabase.WasCreated)
			{
				SynchronizationDatabase.Update();
				flag2 = true;
			}
			if (SocialDatabase != null && !SocialDatabase.WasCreated)
			{
				SocialDatabase.Update();
				flag3 = true;
			}
			bool wasCreated = WasCreated;
			base.Update();
			if (!wasCreated)
			{
				AddServiceEndpoint("http", SPIisWebServiceBindingType.Http, "");
				AddServiceEndpoint("https", SPIisWebServiceBindingType.Https, "");
				base.Update();
			}
		}
		catch
		{
			if (flag)
			{
				try
				{
					ProfileDatabase.Delete();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1684240439u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting UserProfileApplication ProfileDatabase: {0}", ex.ToString());
				}
			}
			if (flag2)
			{
				try
				{
					SynchronizationDatabase.Delete();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1684240440u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting UserProfileApplication SynchronizationDatabase: {0}", ex2.ToString());
				}
			}
			if (flag3)
			{
				try
				{
					SocialDatabase.Delete();
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(1684240441u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting UserProfileApplication SocialDatabase: {0}", ex3.ToString());
				}
			}
			throw;
		}
	}

	public void StartImport(bool fFull)
	{
		StartImport(fFull, null);
	}

	public void StartImport(bool fFull, string connectionName)
	{
		string scenarioName = "UserProfileADImportJob_StartImport";
		uint startTag = TaggingUtilities.ReserveTag(5792143u);
		uint successTag = TaggingUtilities.ReserveTag(5792144u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792145u);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic);
		if (!CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles))
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792146u), "UserProfileApplication.StartImport: Exception thrown: UnauthorizedAccessException(\"Only site admin can start user importing!\")");
			throw new UnauthorizedAccessException("Only site admin can start user importing!");
		}
		if (!NoILMUsed)
		{
			Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
			if (job == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792147u), "UserProfileApplication.StartImport: UserProfileImportJob is null.  Exception thrown: new InvalidOperationException()");
				throw new InvalidOperationException();
			}
			if (job.IsSynchronizationRunning)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792148u), "UserProfileApplication.StartImport: Exception thrown: ImportInProgressException()");
				throw new ImportInProgressException(StringResourceManager.GetString("Exception_UserProfileConfigManager_cs3"));
			}
			SynchronizationRunStopping = false;
			Update();
			UserProfileConfigManager.PostProcessingRunning = false;
			UserProfileConfigManager.PermissionUpdateInProgress = false;
			if (fFull)
			{
				ULS.SendTraceTag(647704u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting profile full synchronization.");
			}
			else
			{
				ULS.SendTraceTag(647705u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting profile incremental synchronization.");
			}
			if (fFull)
			{
				job.runOnceAsFullSync = true;
			}
			if (!job.IsRunning)
			{
				job.IsDisabled = false;
				job.RunNow();
			}
		}
		else
		{
			Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job2 = GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
			if (job2 == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792149u), "UserProfileApplication.StartImport: Exception thrown: InvalidOperationException(\"StartImport :: UserProfileADImportJob could not be obtained\")");
				throw new InvalidOperationException("StartImport :: UserProfileADImportJob could not be obtained");
			}
			RunWithConcurrencyRetries(delegate
			{
				SynchronizationRunStopping = false;
				Update();
			});
			UserProfileConfigManager.PostProcessingRunning = false;
			UserProfileConfigManager.PermissionUpdateInProgress = false;
			if (fFull)
			{
				ULS.SendTraceTag(1083478u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "StartImport :: Starting profile full import.");
			}
			else
			{
				ULS.SendTraceTag(1083479u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "StartImport :: Starting profile incremental import.");
			}
			if (fFull)
			{
				if (string.IsNullOrEmpty(connectionName) || SPServiceApplicationUtilities.GetPartitionOptions(this) == SPPartitionOptions.UnPartitioned)
				{
					PrepareForFirstFullImport(cleanupDNLookup: false);
				}
				else
				{
					Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(this);
					Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = userProfileADImportMappingCollection[connectionName];
					if (userProfileADImportMapping == null)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792150u), "UserProfileApplication.StartImport: Exception thrown: ArgumentException(\"StartImport :: Connection '" + connectionName + "'not found\"");
						throw new ArgumentException("StartImport :: Connection '" + connectionName + "'not found");
					}
					new List<Guid>();
					foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in userProfileADImportMapping.ImportOUs)
					{
						string oU = importOU.OU;
						if (!TryGetPartitionIDFromSynchronizationOU(oU, out var partitionId))
						{
							throw new TenantOUNotFoundException(oU);
						}
						using SqlCommand sqlCommand = new SqlCommand();
						string dbSchema;
						SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionId, out dbSchema);
						sqlCommand.CommandType = CommandType.StoredProcedure;
						sqlCommand.SetCommandText(dbSchema, "profile_ResetDNLookupTable");
						sqlCommand.Parameters.Add(new SqlParameter("@organizationalUnit", oU));
						sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
						try
						{
							profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
							ULS.SendTraceTag(1083483u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: All DNLookup table entries have been reset for OU '{0}'.", oU);
						}
						catch (SqlException ex)
						{
							string text = string.Concat("StartImport :: partitionId for OU '", oU, "' could not be obtained. Skipping... Exception: ", ex, ".");
							ULS.SendTraceTag(1083484u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792151u), text);
						}
					}
					userProfileADImportMapping.SyncCookie = null;
					ULS.SendTraceTag(1083485u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: SyncCookie for connection '{0}' has been reset.", userProfileADImportMapping.DcName);
				}
				job2.lastFullImport = DateTime.UtcNow;
			}
			job2.RunWithConcurrencyRetries(delegate
			{
				job2.IsDisabled = false;
				job2.Update();
			});
			job2.RunNow();
			ULS.SendTraceTag(1083486u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: Profile Import has been started");
		}
		isSynchronizationRunningCachedTime = Environment.TickCount;
		isSynchronizationRunningCached = true;
		sPReliabilityMonitor.Success();
	}

	public void StopImport()
	{
		if (!CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles))
		{
			throw new UnauthorizedAccessException("Only site admin can stop user importing!");
		}
		if (!NoILMUsed)
		{
			if (!string.IsNullOrEmpty(ILMMachineName) && IsSynchronizationRunning)
			{
				SynchronizationRunStopping = true;
				Update();
			}
			return;
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
		if (job == null)
		{
			throw new InvalidOperationException("StopImport :: UserProfileADImportJob could not be obtained");
		}
		job.RunWithConcurrencyRetries(delegate
		{
			job.IsDisabled = true;
			job.Update();
		});
	}

	internal void PrepareForFirstFullImport(bool cleanupDNLookup)
	{
		foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in GetProfileDatabaseSqlSessions())
		{
			if (!cleanupDNLookup)
			{
				using (SqlCommand sqlCommand = new SqlCommand())
				{
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "profile_ResetDNLookupTable");
					try
					{
						sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
						profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
						ULS.SendTraceTag(1083480u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: All DNLookup table entries have been reset.");
					}
					catch (SqlException ex)
					{
						ULS.SendTraceTag(1083481u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "StartImport: Error calling profile_ResetDNLookupTable: {0}.", ex);
						throw;
					}
				}
				continue;
			}
			using SqlCommand sqlCommand2 = new SqlCommand();
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(profileDatabaseSqlSession.SchemaName, "profile_CleanupDNLookupTable");
			try
			{
				sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand2);
				ULS.SendTraceTag(1111364u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: All DNLookup table entries have been removed.");
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1111365u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "StartImport: Error calling profile_TruncateDNLookupTable: {0}.", ex2);
				throw;
			}
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(this);
		foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item in userProfileADImportMappingCollection)
		{
			item.SyncCookie = null;
			ULS.SendTraceTag(1083482u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "StartImport :: SyncCookie for connection '{0}' has been reset.", item.DcName);
		}
	}

	internal SPSiteAdministration GetCentralAdminSite()
	{
		SPAdministrationWebApplication instanceLocalToFarm = SPAdministrationWebApplication.GetInstanceLocalToFarm(base.Farm);
		using SPSite sPSite = instanceLocalToFarm.Sites["/"];
		ULS.SendTraceTag(963865194u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Retrieved central administration site '{0}'.", sPSite.Url);
		return new SPSiteAdministration(sPSite.ID);
	}

	private SPCentralAdministrationRights GetCentralAdminRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		SPCentralAdministrationRights sPCentralAdministrationRights = (SPCentralAdministrationRights)rights;
		if (IncludeCentralAdminReadRights(rights) && SPServiceApplicationUtilities.GetPartitionOptions(this) == SPPartitionOptions.UnPartitioned)
		{
			sPCentralAdministrationRights |= SPCentralAdministrationRights.Read;
		}
		return sPCentralAdministrationRights;
	}

	private static bool IncludeCentralAdminReadRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		if (rights == Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.CrawlPeopleData || rights == Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants)
		{
			return false;
		}
		return true;
	}

	internal bool CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		return CheckAdministrationAccess(rights, requireAllRights: true);
	}

	internal bool CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights, bool requireAllRights)
	{
		if (base.CheckAdministrationAccess((SPCentralAdministrationRights)rights))
		{
			return true;
		}
		if (!requireAllRights)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights userProfileApplicationAdminRights = (Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights)base.GetAdministrationAccessControl().ToAcl().EffectivePermissions();
			if (0 != (userProfileApplicationAdminRights & rights))
			{
				return true;
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights peopleCrawlAdminOverrideRights = GetPeopleCrawlAdminOverrideRights(rights);
		if (peopleCrawlAdminOverrideRights != Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None && base.CheckAdministrationAccess((SPCentralAdministrationRights)peopleCrawlAdminOverrideRights))
		{
			return true;
		}
		if (SPServiceApplicationUtilities.GetPartitionOptions(this) == SPPartitionOptions.UnPartitioned)
		{
			return false;
		}
		return CheckTenantAdminAccess(rights);
	}

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights GetPeopleCrawlAdminOverrideRights(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights userProfileApplicationAdminRights = Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManagePermissions;
		if (0 != (rights & userProfileApplicationAdminRights))
		{
			return Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None;
		}
		return Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.CrawlPeopleData;
	}

	internal static bool CheckTenantAdminAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			return false;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights userProfileApplicationAdminRights = Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.CrawlPeopleData;
		if (0 != (rights & userProfileApplicationAdminRights))
		{
			return false;
		}
		return SPContext.Current.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration;
	}

	internal void DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		if (!CheckAdministrationAccess(rights))
		{
			base.DemandAdministrationAccess((SPCentralAdministrationRights)rights);
		}
	}

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights GetAdminOverrideRights(Microsoft.Office.Server.Administration.UserProfileApplicationUserRights userRights)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights userProfileApplicationAdminRights = Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None;
		if ((userRights & Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures) == Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures)
		{
			userProfileApplicationAdminRights |= Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles;
		}
		if ((userRights & Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite) == Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite)
		{
			userProfileApplicationAdminRights |= Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles;
		}
		if ((userRights & Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures) == Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures)
		{
			userProfileApplicationAdminRights |= Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData;
		}
		if ((userRights & Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing) == Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing)
		{
			userProfileApplicationAdminRights |= Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles;
		}
		return userProfileApplicationAdminRights;
	}

	private void SerializeUserAcl(Guid partitionID, SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl)
	{
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManagePermissions);
		SPAclFormatter sPAclFormatter = new SPAclFormatter();
		GetPartitionProperties(partitionID).SerializedUserAcl = ((acl != null) ? sPAclFormatter.Serialize(acl) : null);
	}

	private string GetSerializedUserAcl(Guid partitionID)
	{
		return GetPartitionProperties(partitionID).SerializedUserAcl;
	}

	internal SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> GetUserAcl(Guid partitionID)
	{
		string serializedUserAcl = GetSerializedUserAcl(partitionID);
		SPAclFormatter sPAclFormatter = new SPAclFormatter();
		return sPAclFormatter.Deserialize<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>(serializedUserAcl);
	}

	internal void SetUserAcl(Guid partitionID, SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> acl)
	{
		SerializeUserAcl(partitionID, acl);
	}

	private TaxonomySession GetTaxonomySession(Guid partitionID)
	{
		return GetTaxonomySession(partitionID, base.ServiceApplicationProxyGroup);
	}

	internal static TaxonomySession GetTaxonomySession(Guid partitionID, SPServiceApplicationProxyGroup proxyGroup)
	{
		try
		{
			SPSiteSubscriptionIdentifier siteSubscriptionId = ((partitionID != SPServiceApplicationUtilities.DefaultPartitionId) ? new SPSiteSubscriptionIdentifier(partitionID) : SPSiteSubscriptionIdentifier.Default);
			SPServiceContext serviceContext = (serviceContext = SPServiceContext.GetContext(proxyGroup, siteSubscriptionId));
			return new TaxonomySession(serviceContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1701131313u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Unable to create TaxonomySession for UserProfileApplication: {0}", ex);
		}
		return null;
	}

	internal void SetMySitePortalUrl(string url, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		SetMySitePortalUrl(url, partitionID);
	}

	internal void SetMySitePortalUrl(string url, Guid partitionID)
	{
		ULS.SendTraceTag(1668690033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Updating UserProfileApplication '{0}' with new MySiteHost '{1}' for PartitionID '{2}'.", base.Name, (url != null) ? url : "null", partitionID);
		GetPartitionProperties(partitionID).CanonicalMySitePortalUrl = url;
	}

	public string GetMySitePortalUrl(SPUrlZone zone)
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		return GetMySitePortalUrl(zone, current);
	}

	internal string GetMySitePortalUrl(SPUrlZone zone, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetMySitePortalUrl(zone, partitionID);
	}

	internal string GetMySitePortalUrl(SPUrlZone zone, Guid partitionID)
	{
		return GetPartitionProperties(partitionID).GetMySitePortalUrl(zone);
	}

	internal void SetSearchCenterUrl(string url, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		GetPartitionProperties(serviceContext).CanonicalSearchCenterUrl = url;
	}

	internal void SetSearchCenterUrl(string url, Guid partitionID)
	{
		GetPartitionProperties(partitionID).CanonicalSearchCenterUrl = url;
	}

	public string GetSearchCenterUrl(SPUrlZone zone)
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		return GetSearchCenterUrl(zone, current);
	}

	internal string GetSearchCenterUrl(SPUrlZone zone, SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		return GetPartitionProperties(serviceContext).GetSearchCenterUrl(zone);
	}

	internal string GetSearchCenterUrl(SPUrlZone zone, Guid partitionID)
	{
		return GetPartitionProperties(partitionID).GetSearchCenterUrl(zone);
	}

	private void Install()
	{
		ULS.SendTraceTag(1869247585u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Installing User Profile Application '{0}'.", base.Name);
		string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("Template", SPUtility.ContextCompatibilityLevel);
		ULS.SendTraceTag(1869247589u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Template path is '{0}'.", versionedGenericSetupPath);
		using (SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin())
		{
			int lCID = sPGlobalAdmin.ServerLanguage.LCID;
			ULS.SendTraceTag(1869247590u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Server LCID is {0}.", lCID);
			profileStoreLanguage = lCID;
			Update();
		}
		InstallJobs();
		InstallProfileStoreCollation();
		InstallMySiteHost();
		ULS.SendTraceTag(1869247593u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application '{0}' installation executing Synchronize() method.", base.Name);
		Synchronize();
		ULS.SendTraceTag(1869247594u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application '{0}' installation complete.", base.Name);
	}

	private void Uninstall()
	{
		RemoveJobs();
	}

	private void Synchronize()
	{
		ULS.SendTraceTag(1869247860u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Synchronizing the User Profile Application '{0}'.", base.Name);
		Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
		SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> userAcl = GetUserAcl(defaultPartitionId);
		if (userAcl.Count == 0)
		{
			string value = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
			userAcl.Add(value, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.None);
			SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
			value = SPClaimProviderManager.Local.EncodeClaim(claim);
			userAcl.Add(value, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.All, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.None);
			SetUserAcl(defaultPartitionId, userAcl);
		}
		if (string.IsNullOrEmpty(GetMySitePortalUrl(ServerApplication.CurrentUrlZone, defaultPartitionId)))
		{
			ULS.SendTraceTag(942762603u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User Profile application '{0}' synchronization aborted because MySiteHost not yet configured.", base.Name);
		}
		else
		{
			InstallPersonalSiteInclusion(defaultPartitionId);
			ULS.SendTraceTag(1869248116u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User Profile application '{0}' synchronization complete.", base.Name);
		}
	}

	public void SetSynchronizationMachine(string strSyncMachineAddress, Guid profileSyncInstanceId, string ilmUserNameInput, SecureString securePassword)
	{
		if (NoILMUsed || IsUpscaleILMUsed)
		{
			throw new InvalidOperationException("SetSynchronizationMachine cannot be used");
		}
	}

	public void SetSynchronizationMachine(string strSyncMachineAddress, Guid profileSyncInstanceId, string ilmUserNameInput, string ilmPasswordInput)
	{
		throw new InvalidOperationException("SetSynchronizationMachine cannot be used");
	}

	internal bool RestartSynchronizationService()
	{
		if (!string.IsNullOrEmpty(ILMMachineName) && SyncServiceInstanceId != Guid.Empty && ILMPassword != null)
		{
			SecureString secureStringValue = ILMPassword.SecureStringValue;
			try
			{
				SetSynchronizationMachine(ILMMachineName, SyncServiceInstanceId, ILMUserName, SPSecureString.ToString(secureStringValue));
				return true;
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1731491702u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.RestartSynchronizationService: Exception {0}", ex);
			}
			catch (InvalidOperationException ex2)
			{
				ULS.SendTraceTag(1731491703u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.RestartSynchronizationService: Exception {0}", ex2);
			}
		}
		return false;
	}

	internal void StartILMProfileSynchronizationJob()
	{
	}

	internal bool StartSynchronizationServiceSetupTimer(string strSyncMachineAddress)
	{
		return false;
	}

	internal void StopSynchronizationService()
	{
	}

	public void ResetSynchronizationMachine()
	{
	}

	public void ResetSynchronizationDatabase()
	{
	}

	internal bool DoesILMServiceExists()
	{
		return GetILMService() != null;
	}

	internal Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance GetILMService()
	{
		return null;
	}

	private static Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance GetILMService(Guid syncServiceId)
	{
		Microsoft.Office.Server.Administration.ProfileSynchronizationService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.ProfileSynchronizationService>("FIMSynchronizationService");
		if (value != null)
		{
			foreach (Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance instance in value.Instances)
			{
				if (instance.Id == syncServiceId)
				{
					return instance;
				}
			}
		}
		return null;
	}

	internal void ResetILMFlags()
	{
		ILMMachineName = string.Empty;
		SyncServiceInstanceId = Guid.Empty;
		ILMUserName = string.Empty;
		if (ilmPasswordId != Guid.Empty)
		{
			try
			{
				ILMPassword.Delete();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731295078u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Could not delete ilmPassword object of Id '{0}', Exception {1}.", ilmPasswordId, ex);
			}
		}
		ilmPasswordId = Guid.Empty;
		ilmInstallStage = ILMInstallStage.MIISPreDatabase;
		try
		{
			Update();
		}
		catch (SPUpdatedConcurrencyException)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.Service.Applications[base.Id] as Microsoft.Office.Server.Administration.UserProfileApplication;
			if (userProfileApplication == null)
			{
				throw;
			}
			userProfileApplication.ILMMachineName = string.Empty;
			userProfileApplication.SyncServiceInstanceId = Guid.Empty;
			userProfileApplication.ILMUserName = string.Empty;
			userProfileApplication.ilmPasswordId = Guid.Empty;
			userProfileApplication.ilmInstallStage = ILMInstallStage.MIISPreDatabase;
			userProfileApplication.Update();
		}
	}

	public string RetriveValidILMMachineName()
	{
		return string.Empty;
	}

	private void BackupILMEncryptionKey(ILMPostSetupConfiguration psc)
	{
		ULS.SendTraceTag(1731486315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exporting the encryption key from the registry key to the database");
		string text = Path.Combine(SetupUtility.InstallLocation, "Data\\miiskmuexport.bin");
		try
		{
			psc.ExportMiisEncryptionKey(text);
			List<byte> list = new List<byte>();
			using (FileStream fileStream = new FileStream(text, FileMode.Open, FileAccess.Read))
			{
				byte[] array = new byte[1024];
				int num = 0;
				while ((num = fileStream.Read(array, 0, array.Length)) > 0)
				{
					byte[] array2 = array;
					foreach (byte item in array2)
					{
						num = checked(num - 1);
						if (num < 0)
						{
							break;
						}
						list.Add(item);
					}
				}
			}
			MiisSyncDBEncryptionKey = list.ToArray();
		}
		finally
		{
			if (File.Exists(text))
			{
				File.Delete(text);
			}
		}
	}

	private void RestoreMiisEncryptionKey(ILMPostSetupConfiguration psc)
	{
		ULS.SendTraceTag(1731486316u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Synchronization database is already initialized. Importing the encryption key for the database into the registry");
		string text = Path.Combine(SetupUtility.InstallLocation, "Data\\miiskmuimport.bin");
		try
		{
			using (FileStream fileStream = new FileStream(text, FileMode.CreateNew, FileAccess.Write))
			{
				fileStream.Write(MiisSyncDBEncryptionKey, 0, MiisSyncDBEncryptionKey.Length);
			}
			psc.ImportMiisEncryptionKey(text);
			if (!psc.ValidateMiisEncryptionKey())
			{
				throw new ConfigurationErrorsException();
			}
		}
		finally
		{
			if (File.Exists(text))
			{
				File.Delete(text);
			}
		}
	}

	private void FinalizeSynchronizationServiceSetup(UserProfileConfigManager upcm, string domainuser, SecureString securePassword)
	{
		try
		{
			if (MiisSyncDBEncryptionKey == null || MiisSyncDBEncryptionKey.Length == 0)
			{
				using ILMPostSetupConfiguration psc = new ILMPostSetupConfiguration(domainuser, null, securePassword, null);
				BackupILMEncryptionKey(psc);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1735209270u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileApplication.FinalizeSynchronizationServiceSetup: Unable to backup FIM encryption key. You MUST backup manually and import whenever the Sync Service is re-started. Exception: {0}.", ex);
		}
		UserProfileConfigManager.UpdateStoreAndCredentialsForInitialManagementAgents(this, domainuser, securePassword);
		UserProfileConfigManager.UpgradeMetaverseAndManagementAgents(upcm);
		try
		{
			isSyncDBInitialized = true;
			ilmInstallStage = ILMInstallStage.Complete;
			Update();
		}
		catch (SPUpdatedConcurrencyException)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.Service.Applications[base.Id] as Microsoft.Office.Server.Administration.UserProfileApplication;
			if (userProfileApplication == null)
			{
				throw;
			}
			userProfileApplication.isSyncDBInitialized = true;
			userProfileApplication.ilmInstallStage = ILMInstallStage.Complete;
			if (MiisSyncDBEncryptionKey != null)
			{
				userProfileApplication.MiisSyncDBEncryptionKey = MiisSyncDBEncryptionKey;
			}
			userProfileApplication.Update();
		}
	}

	internal void RemoveSynchronizationService()
	{
		string value = RetriveValidILMMachineName();
		if (string.IsNullOrEmpty(value) || !IsLocalMachine(value))
		{
			return;
		}
		using ILMPostSetupConfiguration iLMPostSetupConfiguration = new ILMPostSetupConfiguration();
		iLMPostSetupConfiguration.RemoveMiis();
	}

	private static bool IsLocalMachine(string ilmMachineName)
	{
		if (Environment.MachineName.Equals(ilmMachineName, StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		IPHostEntry hostEntry = Dns.GetHostEntry(string.Empty);
		if (ilmMachineName.Equals(hostEntry.HostName, StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		string[] aliases = hostEntry.Aliases;
		foreach (string value in aliases)
		{
			if (ilmMachineName.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		IPAddress[] addressList = hostEntry.AddressList;
		foreach (IPAddress iPAddress in addressList)
		{
			if (ilmMachineName.Equals(iPAddress.ToString(), StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal string DumpSynchronizationStatusToFile()
	{
		string text = Path.Combine(Path.Combine(SetupUtility.InstallLocation, "Data"), "SynchronizationStatus" + base.Id);
		FileInfo fileInfo = null;
		StreamWriter streamWriter = null;
		try
		{
			Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
			SynchronizationStatus synchronizationStatus = job.SynchronizationStatus;
			fileInfo = new FileInfo(text);
			if (fileInfo == null)
			{
				return text;
			}
			if (fileInfo.Exists && fileInfo.LastWriteTime >= job.LastStatusUpdate.ToLocalTime())
			{
				return text;
			}
			if (fileInfo.Exists)
			{
				fileInfo.Delete();
			}
			streamWriter = fileInfo.CreateText();
			if (streamWriter != null)
			{
				foreach (SynchronizationRunStatus item in (IEnumerable<SynchronizationRunStatus>)synchronizationStatus)
				{
					try
					{
						int num = checked(item.Adds + item.NoChanges + item.updates);
						SynchronizationStage stage = (SynchronizationStage)item.stage;
						streamWriter.WriteLine();
						if (!string.IsNullOrEmpty(item.ConnectionName))
						{
							streamWriter.WriteLine(item.ConnectionName);
						}
						streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_Stage") + "                  " + UserProfileConfigManager.GetSynchronizationStageString(stage));
						if (item.adds >= 0)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_Adds") + "                  " + item.adds);
						}
						if (item.updates >= 0)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_Updates") + "                  " + item.updates);
						}
						if (item.nochanges >= 0)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_NoChanges") + "                  " + item.nochanges);
						}
						streamWriter.WriteLine("............................. ");
						if (num >= 0)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_Successes") + "                  " + num);
						}
						if (item.failures >= 0)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_Failures") + "                  " + item.failures);
						}
						streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_BeginTime") + "                  " + item.beginTime);
						if (item.State != SynchronizationState.Running)
						{
							streamWriter.WriteLine(StringResourceManager.GetString("UserProfileApplication_SyncStatus_EndTime") + "                  " + item.endTime);
						}
						streamWriter.WriteLine();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1731342947u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.DumpSynchronizationStatusToFile: Unexpected exception: {0}.", ex);
					}
					streamWriter.WriteLine("-----------------------------------------------------------------");
					streamWriter.WriteLine();
				}
				streamWriter.Flush();
				streamWriter.Close();
				streamWriter = null;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1731342948u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.DumpSynchronizationStatusToFile: Unexpected exception: {0}.", ex2);
		}
		finally
		{
			if (streamWriter != null)
			{
				streamWriter.Flush();
				streamWriter.Close();
			}
		}
		return text;
	}

	internal void TriggerPostSyncOperations()
	{
		if (1 == Interlocked.Exchange(ref startPostImportProcessing, 0))
		{
			SynchronizationPostProcessing(fCompleteRun: true);
			try
			{
				Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = (Microsoft.Office.Server.Administration.UserProfileApplication)base.Service.Applications[base.Id];
				if (!(userProfileApplication != null))
				{
					throw;
				}
				userProfileApplication.startPostImportProcessing = 0;
				userProfileApplication.Update();
			}
		}
		if (1 != Interlocked.Exchange(ref purgeNonimportedObjects, 0))
		{
			return;
		}
		MarkNonimportedObjectsForDeletion();
		try
		{
			Update();
		}
		catch (SPUpdatedConcurrencyException)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication2 = (Microsoft.Office.Server.Administration.UserProfileApplication)base.Service.Applications[base.Id];
			if (userProfileApplication2 != null)
			{
				userProfileApplication2.purgeNonimportedObjects = 0;
				userProfileApplication2.Update();
				return;
			}
			throw;
		}
	}

	internal void SetupResourceManagementDll()
	{
		UserProfileConfigManager.EnsureResourceManagementClientAvailable(RetriveValidILMMachineName(), FIMWebClientTimeOut);
	}

	private void SetupProfileSynchronizationEnginePermissions()
	{
		if (UserProfileConfigManager.PermissionUpdateInProgress)
		{
			return;
		}
		UserProfileConfigManager.PermissionUpdateInProgress = true;
		try
		{
			Hashtable hashtable = new Hashtable();
			try
			{
				string text = ILMUserName;
				if (SPClaimProviderManager.IsEncodedClaim(text))
				{
					text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(text);
				}
				byte[] sidFromAccount = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(text);
				hashtable[ILMUserName.ToLower()] = sidFromAccount;
			}
			catch (UserNotFoundException ex)
			{
				ULS.SendTraceTag(307802u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.SynchronizeMIIS: Error getting SID of user profile synchronization service account: {0}.", ex);
				throw;
			}
			SPAcl<SPCentralAdministrationRights> sPAcl = GetAdministrationAccessControl().ToAcl();
			foreach (SPAce<SPCentralAdministrationRights> item in sPAcl)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights grantRightsMask = (Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights)item.GrantRightsMask;
				if (0 == (grantRightsMask & Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles))
				{
					continue;
				}
				string text2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(item.PrincipalName.ToLower());
				if (!SPClaimProviderManager.IsEncodedClaim(text2) && !Microsoft.Office.Server.UserProfiles.Helpers.IsGroup(text2) && !hashtable.ContainsKey(text2))
				{
					try
					{
						hashtable[text2] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(text2);
					}
					catch (UserNotFoundException)
					{
					}
				}
			}
			if (hashtable.Count <= 0)
			{
				return;
			}
			try
			{
				SynchronizeMIISAdminsList(hashtable);
			}
			catch (SPUpdatedConcurrencyException)
			{
				try
				{
					SynchronizeMIISAdminsList(hashtable);
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(1975367u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.SynchronizeMIIS: Error updating users with FIM permissions on second attempt: {0}.", ex4);
					throw;
				}
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(1630763315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication.SynchronizeMIIS: Error updating users with FIM permissions: {0}.", ex5);
				throw;
			}
		}
		finally
		{
			UserProfileConfigManager.PermissionUpdateInProgress = false;
		}
	}

	internal bool SynchronizationPostProcessing(bool fCompleteRun)
	{
		if (UserProfileConfigManager.PostProcessingRunning)
		{
			return false;
		}
		if (!NoILMUsed && SynchronizationRunStopping)
		{
			return false;
		}
		UserProfileConfigManager.PostProcessingRunning = true;
		try
		{
			ULS.SendTraceTag(1368326u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication.SynchronizationPostProcessing: About to call IMPORTEXPORT_PostImportUserProperties");
			foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in GetProfileDatabaseSqlSessions())
			{
				using SqlCommand sqlCommand = new SqlCommand();
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this).ImportExportPostProcessingPerfEnabled ? "Import_PostImportUserProperties" : "ImportExport_PostImportUserProperties");
				profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(1368327u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication.SynchronizationPostProcessing: Returned from IMPORTEXPORT_PostImportUserProperties");
			if (fCompleteRun && (NoILMUsed || !IsUsersOnlyILMImport))
			{
				ULS.SendTraceTag(1368328u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication.SynchronizationPostProcessing: About to call IMPORTEXPORT_PostImportMembers");
				foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession2 in GetProfileDatabaseSqlSessions())
				{
					using SqlCommand sqlCommand2 = new SqlCommand();
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand2.SetCommandText(profileDatabaseSqlSession2.SchemaName, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this).ImportExportPostProcessingPerfEnabled ? "Import_PostImportMembers" : "ImportExport_PostImportMembers");
					profileDatabaseSqlSession2.Session.ExecuteNonQuery(sqlCommand2);
				}
				ULS.SendTraceTag(1368329u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication.SynchronizationPostProcessing: Returned from IMPORTEXPORT_PostImportMembers");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2122432u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileApplication.SynchronizationPostProcessing: Unhandled exception in post processing: we will retry the next time we call this function. Error: '{0}'", ex.ToString());
			throw;
		}
		finally
		{
			UserProfileConfigManager.PostProcessingRunning = false;
		}
		return true;
	}

	internal void MarkNonimportedObjectsForDeletion()
	{
		string commandText = (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming) ? "ImportExport_PurgeNonimportedObjects_fltUserProfileUPNRenaming" : "ImportExport_PurgeNonimportedObjects");
		foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in GetProfileDatabaseSqlSessions())
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@isUsersOnly", SqlDbType.Bit).Value = IsUsersOnlyILMImport;
			sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, commandText);
			profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
		}
	}

	internal T GetJob<T>() where T : Microsoft.Office.Server.Administration.UserProfileApplicationJob
	{
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationJob jobDefinition in JobDefinitions)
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
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationJob jobDefinition in JobDefinitions)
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
		EnsureAccess(base.Farm.TimerService.ProcessIdentity);
		foreach (Type type in Microsoft.Office.Server.Administration.UserProfileApplicationJob.Types)
		{
			if (!(type == typeof(Microsoft.Office.Server.UserProfiles.UserProfileImportJob)) && !(type == typeof(Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob)))
			{
				InstallJob(type);
			}
		}
	}

	internal void InstallJob(Type type)
	{
		if (!JobExists(type))
		{
			ULS.SendTraceTag(1714581097u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Installing scheduled job '{0}' for app '{1}'.", type, base.Name);
			Type[] types = new Type[1] { typeof(Microsoft.Office.Server.Administration.UserProfileApplication) };
			object[] parameters = new object[1] { this };
			ConstructorInfo constructor = type.GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, types, null);
			if (!(constructor == null))
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationJob userProfileApplicationJob = constructor.Invoke(parameters) as Microsoft.Office.Server.Administration.UserProfileApplicationJob;
				userProfileApplicationJob.Schedule = userProfileApplicationJob.DefaultSchedule;
				userProfileApplicationJob.Update();
				ULS.SendTraceTag(1714581099u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Finished installing scheduled job '{0}' for app '{1}'.", type, base.Name);
			}
		}
	}

	private void RemoveJobs()
	{
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationJob jobDefinition in JobDefinitions)
		{
			jobDefinition.Delete();
		}
	}

	private void InstallPersonalSiteInclusion(Guid partitionID)
	{
		SPWebApplication sPWebApplication = null;
		try
		{
			string canonicalMySitePortalUrl = GetPartitionProperties(partitionID).CanonicalMySitePortalUrl;
			if (!string.IsNullOrEmpty(canonicalMySitePortalUrl) && SPSite.Exists(new Uri(canonicalMySitePortalUrl)))
			{
				using SPSite sPSite = new SPSite(canonicalMySitePortalUrl);
				if (sPSite != null)
				{
					sPWebApplication = sPSite.WebApplication;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(845511025u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Error locating My Site web application: {0}", ex);
		}
		if (!(sPWebApplication != null))
		{
			return;
		}
		string text = string.Empty;
		try
		{
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = new Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration(this, partitionID);
			text = personalSiteConfiguration.PersonalSiteInclusion;
			SPPrefixCollection prefixes = sPWebApplication.Prefixes;
			if (!string.IsNullOrEmpty(text) && !prefixes.Contains(text))
			{
				ULS.SendTraceTag(845511026u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Adding wildcard inclusion for '{0}'", text);
				prefixes.Add(text, SPPrefixType.WildcardInclusion);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(845511027u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error adding wildcard inclusion for '{0}': {1}.", text, ex2);
		}
	}

	private void SynchronizeProfilePropertyLocalization()
	{
		int num = 0;
		Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
		ULS.SendTraceTag(4847305u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "User Profile Application: SynchronizeProfilePropertyLocalization: Starting profile property synchronization.");
		checked
		{
			foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in GetProfileDatabaseSqlSessions())
			{
				foreach (SPLanguage globalInstalledLanguage in SPRegionalSettings.GlobalInstalledLanguages)
				{
					int lCID = globalInstalledLanguage.LCID;
					if (langPackAppliedTenantCount.ContainsKey(lCID))
					{
						continue;
					}
					string text = lCID.ToString(CultureInfo.InvariantCulture);
					string lcidBoundedTextRepresentation = GetLcidBoundedTextRepresentation(lCID);
					ULS.SendTraceTag(1869248363u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User Profile Application: SynchronizeProfilePropertyLocalization: Begin synchronizing profile property display names for language lcid = '{0}', PartitionId = '{1}'.", text, defaultPartitionId.ToString());
					string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("Template", SPUtility.ContextCompatibilityLevel);
					string langPacksApplied = GetLangPacksApplied(profileDatabaseSqlSession.Session.ConnectionString);
					if (langPacksApplied != null && langPacksApplied.Contains(lcidBoundedTextRepresentation))
					{
						continue;
					}
					bool flag = false;
					int num2 = 0;
					do
					{
						try
						{
							UserProfileLocalizationInstaller.Install(profileDatabaseSqlSession.Session, profileDatabaseSqlSession.SchemaName, defaultPartitionId, Path.Combine(versionedGenericSetupPath, "SQL\\SPS\\PeopleDBLoc.xml"), lCID, lCID != profileStoreLanguage);
							SetProfilePropertyLocalizationApplied(profileDatabaseSqlSession.Session.ConnectionString, langPacksApplied, lCID, lcidBoundedTextRepresentation);
							ULS.SendTraceTag(1869248364u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "User Profile Application: SynchronizeProfilePropertyLocalization: Done synchronizing profile property display names for language lcid = '{0}'.", text);
							flag = false;
						}
						catch (PartitionNotFoundException ex)
						{
							ULS.SendTraceTag(4847306u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "User Profile Application: SynchronizeProfilePropertyLocalization: Partition [Id={0}] no longer exists and will be skipped. Error: {1}.", defaultPartitionId, ex.ToString());
							break;
						}
						catch (Exception ex2)
						{
							if (SPUtility.FIsFatalException(ex2))
							{
								throw;
							}
							SqlException ex3 = ex2 as SqlException;
							flag = ex2 is UpdatedConcurrencyException || ex3 != null;
							string text2 = ((ex3 == null) ? string.Empty : string.Format(CultureInfo.InvariantCulture, " (SQLErrorCode:{0})", new object[1] { ex3.Number }));
							if (flag && num2 < 3)
							{
								ULS.SendTraceTag(4546688u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "User Profile Application: SynchronizeProfilePropertyLocalization: Retriable exception occurred applying [LCID={0}] to partition [Id={1}]. RetryCount is [{2}]. Error:{3} {4}", text, defaultPartitionId, num2, text2, ex2.ToString());
								continue;
							}
							ULS.SendTraceTag(4546690u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application: SynchronizeProfilePropertyLocalization: Exception occurred applying [LCID={0}] to partition [Id={1}]. Error:{2} {3}", text, defaultPartitionId, text2, ex2.ToString());
							throw;
						}
						finally
						{
							num2++;
						}
					}
					while (flag && num2 <= 3);
					if (!langPackAppliedTenantCount.ContainsKey(lCID))
					{
						langPackAppliedTenantCount.Add(lCID, 1);
					}
					else
					{
						langPackAppliedTenantCount[lCID]++;
					}
					num++;
					if (num >= 10000)
					{
						ULS.SendTraceTag(284507u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "User Profile Application: Pausing synchronizing profile property display names after performing {0} language installations. Will resume on next job iteration.", num);
						return;
					}
				}
				ULS.SendTraceTag(1843683u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "User Profile Application: SynchronizeProfilePropertyLocalization: Done synchronizing profile property display names for PartitionId = '{0}'.", defaultPartitionId.ToString());
			}
		}
	}

	private string GetLcidBoundedPrefix(int lcid)
	{
		string text = lcid.ToString(CultureInfo.InvariantCulture);
		return "[" + text + ":";
	}

	private string GetLcidBoundedTextRepresentation(int lcid)
	{
		return GetLcidBoundedPrefix(lcid) + GetIntlDllFileVersionString(lcid) + ']';
	}

	private void SetProfilePropertyLocalizationApplied(string connectionString, string langPacksApplied, int lcid, string strLcidBoundedTextRepresentation)
	{
		if (langPacksApplied == null)
		{
			langPacksApplied = string.Empty;
		}
		string lcidBoundedPrefix = GetLcidBoundedPrefix(lcid);
		int num = langPacksApplied.IndexOf(lcidBoundedPrefix, StringComparison.Ordinal);
		if (num != -1)
		{
			int num2 = langPacksApplied.IndexOf(']', num);
			langPacksApplied = ((num2 == -1) ? langPacksApplied.Remove(num) : langPacksApplied.Remove(num, checked(num2 - num + 1)));
		}
		langPacksApplied += strLcidBoundedTextRepresentation;
		SetLangPacksApplied(connectionString, langPacksApplied);
	}

	private static string GetIntlDllFileVersionString(int lcid)
	{
		AssemblyName name = Assembly.GetExecutingAssembly().GetName();
		AssemblyName assemblyName = (AssemblyName)name.Clone();
		assemblyName.Name = "Microsoft.Office.Server.intl";
		Assembly assembly = Assembly.Load(assemblyName);
		try
		{
			CultureInfo cultureInfo = new CultureInfo(lcid);
			try
			{
				Assembly satelliteAssembly = assembly.GetSatelliteAssembly(cultureInfo);
				assembly = satelliteAssembly;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(284508u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User Profile Application: Unable to load satellite assembly for lcid {0} specific culture '{1}'. Trying parent culture '{2}'. Exception details: {3}", lcid, cultureInfo.Name, cultureInfo.Parent.Name, ex);
				Assembly satelliteAssembly2 = assembly.GetSatelliteAssembly(cultureInfo.Parent);
				assembly = satelliteAssembly2;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(284509u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "User Profile Application: Unable to load satellite assembly for lcid {0}. Using neutral language assembly version. Exception details: {1}", lcid, ex2);
		}
		FileVersionInfo versionInfo = FileVersionInfo.GetVersionInfo(assembly.Location);
		return versionInfo.FileVersion;
	}

	private void InstallProfileStoreCollation()
	{
		if (profileStoreCollationId != -1)
		{
			return;
		}
		using SPSiteAdministration sPSiteAdministration = GetCentralAdminSite();
		using SPSite sPSite = new SPSite(sPSiteAdministration.Url);
		profileStoreCollationId = sPSite.RootWeb.RegionalSettings.Collation;
		Update();
		ULS.SendTraceTag(1869248367u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Set profile store default collation to {0}.", profileStoreCollationId.ToString(CultureInfo.InvariantCulture));
	}

	private static string GetDefaultPersonalSiteInclusion(SPSite siteMySiteHost)
	{
		string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(siteMySiteHost.ServerRelativeUrl.TrimStart('/'));
		return text + "personal";
	}

	internal void SetMySiteHost(SPSite siteMySiteHost)
	{
		SetMySiteHost(siteMySiteHost, SPServiceApplicationUtilities.DefaultPartitionId);
	}

	internal void SetMySiteHost(SPSite siteMySiteHost, string personalSiteDefaultInclusion, SiteNameFormat nameFormat)
	{
		SetMySiteHost(siteMySiteHost, personalSiteDefaultInclusion, SPServiceApplicationUtilities.DefaultPartitionId, nameFormat);
	}

	private void SetMySiteHost(SPSite siteMySiteHost, Guid partitionID)
	{
		if (siteMySiteHost == null)
		{
			throw new ArgumentNullException("siteMySiteHost");
		}
		SetMySiteHost(siteMySiteHost, GetDefaultPersonalSiteInclusion(siteMySiteHost), partitionID);
	}

	private void SetMySiteHost(SPSite siteMySiteHost, string personalSiteDefaultInclusion, Guid partitionID)
	{
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = new Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration(this, partitionID);
		SetMySiteHost(siteMySiteHost, personalSiteDefaultInclusion, partitionID, personalSiteConfiguration.PersonalSiteFormat);
	}

	internal void SetMySiteHost(Guid partitionID, SPSite siteMySiteHost, SPPrefix personalSitePrefix, SiteNameFormat nameFormat)
	{
		string personalSiteDefaultInclusion = GetDefaultPersonalSiteInclusion(siteMySiteHost);
		if (personalSitePrefix != null)
		{
			personalSiteDefaultInclusion = personalSitePrefix.Name;
		}
		SetMySiteHost(siteMySiteHost, personalSiteDefaultInclusion, partitionID, nameFormat);
	}

	internal void SetMySiteHost(SPSite siteMySiteHost, string personalSiteDefaultInclusion, Guid partitionID, SiteNameFormat nameFormat)
	{
		if (siteMySiteHost == null)
		{
			throw new ArgumentNullException("siteMySiteHost");
		}
		ULS.SendTraceTag(1869248368u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Setting My Site hosting site to ('{0}') for User Profile Application '{1}'.", siteMySiteHost.Url, base.Name);
		EnsureAccess(siteMySiteHost.WebApplication.ApplicationPool);
		ULS.SendTraceTag(1718563432u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Ensuring My Site hosting web app enables Self Service Site Creation for User Profile Application '{0}'.", siteMySiteHost.Url);
		if (!siteMySiteHost.WebApplication.SelfServiceSiteCreationEnabled)
		{
			SPWebApplication sPWebApplication = (SPWebApplication)siteMySiteHost.WebApplication.Clone();
			sPWebApplication.SelfServiceSiteCreationEnabled = true;
			sPWebApplication.Update();
		}
		ULS.SendTraceTag(1869248369u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Ensuring wildcard managed path ('{0}') exists for creating My Sites.", personalSiteDefaultInclusion);
		SPPrefixCollection sPPrefixCollection = null;
		if (siteMySiteHost.HostHeaderIsSiteName)
		{
			ULS.SendTraceTag(1634743650u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Ensuring HostHeader wildcard managed path exists.");
			sPPrefixCollection = SPWebService.ContentService.HostHeaderPrefixes;
		}
		else
		{
			ULS.SendTraceTag(1634743651u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Ensuring normal wildcard managed path exists.");
			SPWebApplication sPWebApplication2 = (SPWebApplication)siteMySiteHost.WebApplication.Clone();
			sPPrefixCollection = sPWebApplication2.Prefixes;
		}
		if (!sPPrefixCollection.Contains(personalSiteDefaultInclusion))
		{
			ULS.SendTraceTag(1869248370u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Adding wildcard inclusion for '{0}'", personalSiteDefaultInclusion);
			try
			{
				sPPrefixCollection.Add(personalSiteDefaultInclusion, SPPrefixType.WildcardInclusion);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869248371u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error adding wildcard inclusion for '{0}': {1}.", personalSiteDefaultInclusion, ex);
			}
		}
		CreatePersonalSiteQuotaTemplate();
		ULS.SendTraceTag(1869248372u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Updating personal site inclusion for User Profile Application '{0}'.", base.Name);
		string strCanonicalMySitePortalUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(siteMySiteHost.Url);
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = new Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration(this, partitionID);
		personalSiteConfiguration.CommitPersonalSiteSettings(strCanonicalMySitePortalUrl, personalSiteDefaultInclusion, nameFormat, personalSiteConfiguration.PersonalSiteReaders, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
		ULS.SendTraceTag(1869248376u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "My Site hosting site is set to be ('{0}') for User Profile Application '{1}'!", GetMySitePortalUrl(SPUrlZone.Default, partitionID), base.Name);
	}

	internal static void CreatePersonalSiteQuotaTemplate()
	{
		ULS.SendTraceTag(1869248373u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Ensuring quota exists for new personal sites...");
		using SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin();
		string stringUsingInstalledLanguage = StringResourceManager.GetStringUsingInstalledLanguage("SiteAdminPersonalSite_QuotaTemplateName_Text");
		SPQuotaTemplate sPQuotaTemplate = sPGlobalAdmin.Config.QuotaTemplates[stringUsingInstalledLanguage];
		if (sPQuotaTemplate == null)
		{
			ULS.SendTraceTag(1869248374u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Creating quota template '{0}' for personal sites.", stringUsingInstalledLanguage);
			sPQuotaTemplate = new SPQuotaTemplate();
			sPQuotaTemplate.Name = stringUsingInstalledLanguage;
			sPQuotaTemplate.StorageMaximumLevel = 104857600L;
			sPQuotaTemplate.StorageWarningLevel = 83886080L;
			sPQuotaTemplate.UserCodeMaximumLevel = 300.0;
			sPQuotaTemplate.UserCodeWarningLevel = 200.0;
			sPGlobalAdmin.Config.QuotaTemplates.Add(sPQuotaTemplate);
			ULS.SendTraceTag(1869248375u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Quota template for personal sites created.");
		}
	}

	private void InstallMySiteHost()
	{
		if (!AutoProvisionMySiteHost)
		{
			return;
		}
		string canonicalMySitePortalUrl = GetPartitionProperties(SPServiceApplicationUtilities.DefaultPartitionId).CanonicalMySitePortalUrl;
		if (!string.IsNullOrEmpty(canonicalMySitePortalUrl))
		{
			return;
		}
		ULS.SendTraceTag(1869248610u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Begin provisioning My Site host for UserProfileApplication '{0}'.", base.Name);
		SPFarmConfigurationWizardSettings local = SPFarmConfigurationWizardSettings.Local;
		if (null == local)
		{
			ULS.SendTraceTag(963865196u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "No FarmConfigurationWizardSettings for this Farm.");
			return;
		}
		SPWebApplication defaultWebApplication = local.DefaultWebApplication;
		if (null == defaultWebApplication)
		{
			ULS.SendTraceTag(1869248611u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "No My Site host web application set for this Farm.");
			return;
		}
		defaultWebApplication = (SPWebApplication)defaultWebApplication.Clone();
		ULS.SendTraceTag(1869248613u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Retrieved My Site web application '{0}'.", defaultWebApplication.Name);
		string text = "my";
		text = text.TrimStart('/').TrimEnd('/');
		string text2 = defaultWebApplication.GetResponseUri(SPUrlZone.Default).AbsoluteUri + text;
		ULS.SendTraceTag(1869248615u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "My Site host path is '{0}'.", text2);
		if (!string.IsNullOrEmpty(text) && !defaultWebApplication.Prefixes.Contains(text))
		{
			defaultWebApplication.Prefixes.Add(text, SPPrefixType.ExplicitInclusion);
			ULS.SendTraceTag(1869248616u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Added explicit inclusion '{0}' for web application '{1}'.", text, defaultWebApplication.Name);
		}
		SPSite sPSite = null;
		try
		{
			SPSite sPSite2 = new SPSite(text2);
			if (sPSite2.ServerRelativeUrl.StartsWith("/" + text, StringComparison.OrdinalIgnoreCase))
			{
				sPSite = sPSite2;
			}
			else
			{
				sPSite2.Close();
			}
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(1869248617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Validating My Site web application '{0}', file not found exception: {1}.", text2, ex);
		}
		if (sPSite == null || !sPSite.RootWeb.Provisioned)
		{
			ULS.SendTraceTag(1869248618u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "My Site host does not exist, creating.");
			int lCID;
			using (SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin())
			{
				lCID = sPGlobalAdmin.ServerLanguage.LCID;
				ULS.SendTraceTag(1869248619u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Server LCID is {0}.", lCID);
			}
			using SPSiteAdministration sPSiteAdministration = GetCentralAdminSite();
			string text3 = sPSiteAdministration.OwnerLoginName;
			if (defaultWebApplication.UseClaimsAuthentication)
			{
				SPClaim claim = SPActiveDirectoryClaimProvider.CreateUserClaim(text3);
				text3 = SPClaimProviderManager.Local.EncodeClaim(claim);
				ULS.SendTraceTag(1668231542u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Detected My Site web application is using claims authentication.");
			}
			ULS.SendTraceTag(1869248621u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SSP administration site owner is '{0}'.", text3);
			ULS.SendTraceTag(1869248622u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Creating My Site host '{0}'.", base.Name);
			if (sPSite == null)
			{
				sPSite = defaultWebApplication.Sites.Add(text2, StringResourceManager.GetString("MultPages_MySite_Label"), null, checked((uint)lCID), "SPSMSITEHOST#0", text3, text3, sPSiteAdministration.OwnerEmail);
				sPSite.RootWeb.Update();
			}
			else
			{
				sPSite.RootWeb.ApplyWebTemplate("SPSMSITEHOST#0");
			}
			ULS.SendTraceTag(1869248623u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "My Site Host '{0}' created.", text2);
		}
		ULS.SendTraceTag(1869248624u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Setting My Site Host URL to '{0}'.", text2);
		SetMySiteHost(sPSite, SPServiceApplicationUtilities.DefaultPartitionId);
		sPSite?.Close();
		ULS.SendTraceTag(1869248627u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "End provisioning My Site host for UserProfileApplication '{0}'.", base.Name);
	}

	internal string NormalizeConnectionSynchronizationOU(string connectionSynchronizationOU)
	{
		return NormalizeConnectionSynchronizationOU(connectionSynchronizationOU, throwIfNoOU: true);
	}

	internal string NormalizeConnectionSynchronizationOU(string connectionSynchronizationOU, bool throwIfNoOU)
	{
		connectionSynchronizationOU = connectionSynchronizationOU.ToUpper(CultureInfo.InvariantCulture);
		if (SPServiceApplicationUtilities.GetPartitionOptions(this) != SPPartitionOptions.UnPartitioned && NoILMUsed)
		{
			Match match = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.regExForUnescapedOU.Match(connectionSynchronizationOU);
			if (!match.Success || match.Groups.Count < 2)
			{
				if (throwIfNoOU)
				{
					throw new ArgumentException("NormalizeConnectionSynchronizationOU :: structure of connectionSynchronizationOU '" + connectionSynchronizationOU + "' is not recognized.");
				}
				return connectionSynchronizationOU;
			}
			connectionSynchronizationOU = match.Groups[1].ToString();
		}
		return connectionSynchronizationOU;
	}

	internal bool UpdateCreateSyncConnection(string connectionName, string connectionForestName, string connectionDomain, string connectionUserName, SecureString connectionPassword, string connectionServerName, int connectionPort, bool connectionUseSSL, bool connectionUseDisabledFilter, string connectionNamingContext, string connectionSynchronizationOU, string connectionClaimProviderTypeValue, string connectionClaimProviderIdValue, string adClaimIDMapAttribute, bool connectionFilterOutUnlicensed)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(connectionSynchronizationOU))
		{
			connectionSynchronizationOU = NormalizeConnectionSynchronizationOU(connectionSynchronizationOU);
		}
		else if (!NoILMUsed)
		{
			throw new ArgumentException("ConnectionSynchronizationOU must be supplied when updating or creating a FIM synchronization connection");
		}
		if (!NoILMUsed)
		{
			Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance iLMService = GetILMService();
			if (iLMService == null || iLMService.Status != SPObjectStatus.Online)
			{
				throw new ArgumentException("Profile Synchronization Service is not running", string.Empty);
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this);
		if (proxy == null)
		{
			throw new ArgumentException("Can not get to the proxy. Please verify that the proxy is running.", string.Empty);
		}
		if (!NoILMUsed && IsSynchronizationRunning)
		{
			throw new ArgumentException("A Sync run is currently in progress.", string.Empty);
		}
		ULS.SendTraceTag(1083487u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateCreateSyncConnection :: enter: NoILMUsed='{0}', connectionName='{1}', connectionNamingContext='{2}', connectionSynchronizationOU='{3}', connectionServerName='{4}', connectionForestName='{5}', connectionDomain='{6}', connectionUserName='{7}', connectionFilterOutUnlicensed='{8}'.", NoILMUsed, connectionName, connectionNamingContext, connectionSynchronizationOU, connectionServerName, connectionForestName, connectionDomain, connectionUserName, connectionFilterOutUnlicensed);
		bool flag = false;
		if (proxy != null)
		{
			Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
			using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
			{
				UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(proxy, defaultPartitionId);
				if (userProfileConfigManager != null)
				{
					ULS.SendTraceTag(299724u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Got UserProfileConfigManager");
					ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
					if (connectionManager != null)
					{
						ULS.SendTraceTag(299725u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Got ConnectionManager");
						Connection connection = connectionManager[connectionName];
						if (connection == null)
						{
							ULS.SendTraceTag(299726u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Connection named {0} does not exit. Creating one.", connectionName);
							List<DirectoryServiceNamingContext> list = new List<DirectoryServiceNamingContext>();
							List<string> list2 = new List<string>();
							List<string> containersExcluded = new List<string>();
							List<bool> list3 = new List<bool>();
							List<string> preferredDomainControllers = new List<string>();
							if (!string.IsNullOrEmpty(connectionSynchronizationOU))
							{
								ULS.SendTraceTag(299727u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Adding OU to list.");
								list2.Add(connectionSynchronizationOU);
								list3.Add(connectionFilterOutUnlicensed);
							}
							Guid objectGuid = GetObjectGuid(connectionServerName, connectionPort, connectionNamingContext, connectionDomain, connectionUserName, connectionPassword, connectionUseSSL);
							if (objectGuid != Guid.Empty)
							{
								DirectoryServiceNamingContext item = new DirectoryServiceNamingContext(connectionNamingContext, connectionForestName, isDomain: true, objectGuid, list2, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers: false);
								ULS.SendTraceTag(299728u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Adding Naming Context to the connection.");
								list.Add(item);
								if (!NoILMUsed)
								{
									DirectoryServiceConnection directoryServiceConnection = connectionManager.AddActiveDirectoryConnection(ConnectionType.ActiveDirectory, connectionName, connectionForestName, connectionUseSSL, connectionDomain, connectionUserName, connectionPassword, list, connectionClaimProviderTypeValue, connectionClaimProviderIdValue, adClaimIDMapAttribute);
									if (directoryServiceConnection != null)
									{
										Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
										try
										{
											job.RunAsFullImport.Add(connectionName);
											job.Update();
										}
										catch (SPUpdatedConcurrencyException)
										{
											job = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)job.Clone();
											job.RunAsFullImport.Add(connectionName);
											job.Update();
										}
										ULS.SendTraceTag(1083488u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Created ActiveDirectoryConnection.");
										result = true;
									}
								}
								else
								{
									connectionManager.AddActiveDirectoryImportConnection(ConnectionType.ActiveDirectoryImport, Guid.NewGuid(), connectionName, connectionForestName, connectionUseSSL, connectionUseDisabledFilter, string.Empty, connectionDomain, connectionUserName, connectionPassword, list, list3, connectionClaimProviderTypeValue, connectionClaimProviderIdValue, adClaimIDMapAttribute);
									ULS.SendTraceTag(1083489u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Created ActiveDirectoryImportConnection '{0}' for NamingContext '{1}' that includes SynchronizationOU '{2}'.", connectionName, connectionNamingContext, connectionSynchronizationOU);
									result = true;
								}
							}
							else
							{
								ULS.SendTraceTag(1752775031u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateCreateSyncConnection :: GetObjectGuid failed.");
							}
						}
						else
						{
							ULS.SendTraceTag(1752775032u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Connection named {0} exits. Editing..", connectionName);
							if (!NoILMUsed)
							{
								if (connection is ActiveDirectoryConnection activeDirectoryConnection)
								{
									ULS.SendTraceTag(1752775033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Found AD Connection");
									activeDirectoryConnection.SetCredentials(connectionDomain, connectionUserName, connectionPassword);
									List<DirectoryServiceNamingContext> namingContexts = activeDirectoryConnection.NamingContexts;
									foreach (DirectoryServiceNamingContext item3 in namingContexts)
									{
										if (item3.DistinguishedName.Equals(connectionNamingContext))
										{
											ULS.SendTraceTag(1752775034u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Adding OU to list.");
											flag = true;
											List<string> containersIncluded = item3.ContainersIncluded;
											if (!containersIncluded.Contains(connectionSynchronizationOU))
											{
												containersIncluded.Add(connectionSynchronizationOU);
											}
											if (containersIncluded.Contains(""))
											{
												containersIncluded.Remove("");
											}
											item3.ContainersIncluded = containersIncluded;
											if (item3.ContainersExcluded.Contains(item3.DistinguishedName))
											{
												List<string> containersExcluded2 = item3.ContainersExcluded;
												containersExcluded2.Remove(item3.DistinguishedName);
												item3.ContainersExcluded = containersExcluded2;
											}
											break;
										}
									}
									if (!flag)
									{
										List<string> list4 = new List<string>();
										List<string> containersExcluded3 = new List<string>();
										List<string> preferredDomainControllers2 = new List<string>();
										ULS.SendTraceTag(299732u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Adding OU to list.");
										list4.Add(connectionSynchronizationOU);
										Guid objectGuid2 = GetObjectGuid(connectionServerName, connectionPort, connectionNamingContext, connectionDomain, connectionUserName, connectionPassword, connectionUseSSL);
										if (objectGuid2 != Guid.Empty)
										{
											DirectoryServiceNamingContext item2 = new DirectoryServiceNamingContext(connectionNamingContext, connectionForestName, isDomain: true, objectGuid2, list4, containersExcluded3, preferredDomainControllers2, useOnlyPreferredDomainControllers: false);
											ULS.SendTraceTag(299733u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Adding Naming Context to the connection.");
											namingContexts.Add(item2);
										}
										else
										{
											ULS.SendTraceTag(1083490u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UpdateCreateSyncConnection :: GetObjectGuid failed.");
										}
									}
									activeDirectoryConnection.NamingContexts = namingContexts;
									activeDirectoryConnection._SetCredentials(connectionUserName, connectionPassword);
									activeDirectoryConnection.Update();
									Microsoft.Office.Server.UserProfiles.UserProfileImportJob job2 = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
									try
									{
										job2.RunAsFullImport.Add(connectionName);
										job2.Update();
									}
									catch (SPUpdatedConcurrencyException)
									{
										job2 = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)job2.Clone();
										job2.RunAsFullImport.Add(connectionName);
										job2.Update();
									}
									result = true;
								}
							}
							else
							{
								if (!(connection is ActiveDirectoryImportConnection activeDirectoryImportConnection))
								{
									throw new ArgumentException("UpdateCreateSyncConnection :: Connection '" + connectionName + "' is not an ActiveDirectoryImport connection!");
								}
								ULS.SendTraceTag(1083491u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: Found ActiveDirectoryImport Connection");
								activeDirectoryImportConnection.SetCredentials(connectionDomain, connectionUserName, connectionPassword);
								if (!string.IsNullOrEmpty(connectionSynchronizationOU))
								{
									foreach (DirectoryServiceNamingContext namingContext in activeDirectoryImportConnection.NamingContexts)
									{
										if (string.Compare(namingContext.DistinguishedName, connectionNamingContext, StringComparison.OrdinalIgnoreCase) == 0)
										{
											flag = true;
											ULS.SendTraceTag(1083520u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateCreateSyncConnection :: Adding SynchronizationOU '{0}' to ActiveDirectoryImport Connection '{1}' with FilterOutUnlicensed '{2}'.", connectionSynchronizationOU, connectionName, connectionFilterOutUnlicensed);
											List<string> list5 = new List<string>();
											list5.Add(connectionSynchronizationOU);
											List<string> importOUs = list5;
											List<bool> list6 = new List<bool>();
											list6.Add(connectionFilterOutUnlicensed);
											List<bool> filterOutUnlicensedIn = list6;
											activeDirectoryImportConnection.AddImportOUs(importOUs, filterOutUnlicensedIn);
											break;
										}
									}
									if (!flag)
									{
										throw new ArgumentException("UpdateCreateSyncConnection :: Connection '" + connectionName + "' does not have NamingContext '" + connectionNamingContext + "': we do not support > 1 naming context per ActiveDirectoryImport connection!");
									}
								}
								if (string.Compare(activeDirectoryImportConnection.Server, connectionServerName, StringComparison.OrdinalIgnoreCase) != 0)
								{
									throw new ArgumentException("UpdateCreateSyncConnection :: does not handle DC name change from '" + activeDirectoryImportConnection.Server + "' to '" + connectionServerName + "'!");
								}
								result = true;
							}
						}
					}
				}
			}
		}
		ULS.SendTraceTag(1083522u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateCreateSyncConnection :: return.");
		return result;
	}

	internal bool RemoveOUFromSyncConnection(string connectionName, string connectionDomain, string connectionUserName, SecureString connectionPassword, string connectionNamingContext, string connectionSynchronizationOU)
	{
		bool result = true;
		connectionSynchronizationOU = NormalizeConnectionSynchronizationOU(connectionSynchronizationOU);
		if (!NoILMUsed)
		{
			Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance iLMService = GetILMService();
			if (iLMService == null || iLMService.Status != SPObjectStatus.Online)
			{
				throw new ArgumentException("Profile Synchronization Service is not running", "profileSyncInstanceId");
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this);
		if (proxy == null)
		{
			throw new ArgumentException("Can not get to the proxy. Please verify that the proxy is running.", string.Empty);
		}
		if (!NoILMUsed && IsSynchronizationRunning)
		{
			throw new ArgumentException("A Sync run is currently in progress.", string.Empty);
		}
		ULS.SendTraceTag(1083523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: enter: NoILMUsed='{0}', connectionName='{1}', connectionNamingContext='{2}', connectionSynchronizationOU='{3}', connectionDomain='{4}', connectionUserName='{5}'.", NoILMUsed, connectionName, connectionNamingContext, connectionSynchronizationOU, connectionDomain, connectionUserName);
		bool flag = false;
		if (proxy != null)
		{
			Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
			using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
			{
				UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(proxy, defaultPartitionId);
				if (userProfileConfigManager != null)
				{
					ULS.SendTraceTag(299735u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Got UserProfileConfigManager");
					ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
					if (connectionManager != null)
					{
						ULS.SendTraceTag(299736u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Got ConnectionManager");
						Connection connection = connectionManager[connectionName];
						if (connection != null)
						{
							ULS.SendTraceTag(299737u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Connection named {0} exits. Editing..", connectionName);
							if (!NoILMUsed)
							{
								if (connection is ActiveDirectoryConnection activeDirectoryConnection)
								{
									ULS.SendTraceTag(299738u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Found AD Connection");
									List<DirectoryServiceNamingContext> namingContexts = activeDirectoryConnection.NamingContexts;
									foreach (DirectoryServiceNamingContext item in namingContexts)
									{
										if (!item.DistinguishedName.Equals(connectionNamingContext))
										{
											continue;
										}
										ULS.SendTraceTag(299739u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Removing OU from list.");
										List<string> containersIncluded = item.ContainersIncluded;
										if (containersIncluded.Contains(connectionSynchronizationOU))
										{
											containersIncluded.Remove(connectionSynchronizationOU);
											if (containersIncluded.Count == 0)
											{
												List<string> containersExcluded = item.ContainersExcluded;
												containersExcluded.Add(item.DistinguishedName);
												item.ContainersExcluded = containersExcluded;
											}
											item.ContainersIncluded = containersIncluded;
											flag = true;
										}
										break;
									}
									if (flag)
									{
										activeDirectoryConnection.NamingContexts = namingContexts;
										activeDirectoryConnection._SetCredentials(connectionUserName, connectionPassword);
										activeDirectoryConnection.Update();
										Microsoft.Office.Server.UserProfiles.UserProfileImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
										try
										{
											job.RunAsFullImport.Add(connectionName);
											job.Update();
										}
										catch (SPUpdatedConcurrencyException)
										{
											job = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)job.Clone();
											job.RunAsFullImport.Add(connectionName);
											job.Update();
										}
									}
									result = true;
								}
								else
								{
									ULS.SendTraceTag(1872276u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: Did not find Connection for '" + connectionName + "' - skipping delete of OU '" + connectionSynchronizationOU + "'.");
								}
							}
							else
							{
								if (!(connection is ActiveDirectoryImportConnection activeDirectoryImportConnection))
								{
									throw new ArgumentException("RemoveOUFromSyncConnection :: Connection '" + connectionName + "' is not an ActiveDirectoryImport connection!");
								}
								ULS.SendTraceTag(1083524u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: Found ActiveDirectoryImport Connection");
								activeDirectoryImportConnection.SetCredentials(connectionDomain, connectionUserName, connectionPassword);
								bool flag2 = false;
								foreach (DirectoryServiceNamingContext namingContext in activeDirectoryImportConnection.NamingContexts)
								{
									if (string.Compare(namingContext.DistinguishedName, connectionNamingContext, StringComparison.OrdinalIgnoreCase) == 0)
									{
										flag2 = true;
										if (!namingContext.ContainersIncluded.Contains(connectionSynchronizationOU))
										{
											ULS.SendTraceTag(1083525u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "RemoveOUFromSyncConnection :: SynchronizationOU '{0}' does not exist in ActiveDirectoryImport Connection '{1}': no changes made.", connectionSynchronizationOU, connectionName);
											break;
										}
										ULS.SendTraceTag(1083526u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: Removing SynchronizationOU '{0}' from ActiveDirectoryImport Connection '{1}'.", connectionSynchronizationOU, connectionName);
										List<string> list = new List<string>();
										list.Add(connectionSynchronizationOU);
										List<string> importOUs = list;
										activeDirectoryImportConnection.RemoveImportOUs(importOUs);
										break;
									}
								}
								if (!flag2)
								{
									throw new ArgumentException("RemoveOUFromSyncConnection :: Connection '" + connectionName + "' does not have NamingContext '" + connectionNamingContext + "': we do not support > 1 naming context per ActiveDirectoryImport connection!");
								}
								result = true;
							}
						}
						else
						{
							ULS.SendTraceTag(1872277u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: Did not find ConnectionDataSource for '" + connectionName + "' - skipping delete of OU '" + connectionSynchronizationOU + "'.");
						}
					}
					else
					{
						ULS.SendTraceTag(1872278u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: Did not find ConnectionManager for '" + connectionName + "' - skipping delete of OU '" + connectionSynchronizationOU + "'.");
					}
				}
				else
				{
					ULS.SendTraceTag(1872279u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RemoveOUFromSyncConnection :: Did not find ConfigManager for '" + connectionName + "' - skipping delete of OU '" + connectionSynchronizationOU + "'.");
				}
			}
		}
		ULS.SendTraceTag(1083527u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RemoveOUFromSyncConnection :: return.");
		return result;
	}

	internal static Guid GetObjectGuid(string server, int portNumber, string namingContext, string domain, string userName, SecureString securePassword, bool fUseSSL)
	{
		ULS.SendTraceTag(299740u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: server = {0}", server);
		ULS.SendTraceTag(299741u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: portNumber = {0}", portNumber);
		ULS.SendTraceTag(299742u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: namingContext = {0}", namingContext);
		ULS.SendTraceTag(299743u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: domain = {0}", domain);
		ULS.SendTraceTag(299744u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: userName = {0}", userName);
		ULS.SendTraceTag(299745u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: fUseSSL = {0}", fUseSSL);
		LdapConnection ldapConnection = new LdapConnection(new LdapDirectoryIdentifier(server, portNumber));
		string password = Marshal.PtrToStringBSTR(Marshal.SecureStringToBSTR(securePassword));
		NetworkCredential credential = new NetworkCredential(userName, password, domain);
		ldapConnection.Credential = credential;
		ldapConnection.SessionOptions.ProtocolVersion = 3;
		if (fUseSSL)
		{
			ldapConnection.SessionOptions.SecureSocketLayer = true;
		}
		SearchRequest request = new SearchRequest(namingContext, "(objectClass=*)", SearchScope.Base, "objectGuid");
		ULS.SendTraceTag(299746u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: Calling SendRequest");
		SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
		if (searchResponse.Entries.Count > 0)
		{
			ULS.SendTraceTag(299747u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: Getting searchResponse data");
			foreach (DirectoryAttribute value in searchResponse.Entries[0].Attributes.Values)
			{
				ULS.SendTraceTag(299776u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetObjectGuid :: attribute = {0}, count = {1}", value.Name, value.Count);
				if (value.Name.Equals("objectGUID") && value.Count > 0)
				{
					byte[] b = (byte[])value[0];
					return new Guid(b);
				}
			}
		}
		ldapConnection?.Dispose();
		return Guid.Empty;
	}

	internal bool UpdateSyncConnectionCredentials(string connectionName, string connectionUserName, SecureString connectionPassword)
	{
		bool result = false;
		if (!NoILMUsed)
		{
			Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance iLMService = GetILMService();
			if (iLMService == null || iLMService.Status != SPObjectStatus.Online)
			{
				throw new ArgumentException("Profile Synchronization Service is not running", "profileSyncInstanceId");
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(this);
		if (proxy == null)
		{
			throw new ArgumentException("Can not get to the proxy. Please verify that the proxy is running.", string.Empty);
		}
		if (!NoILMUsed && IsSynchronizationRunning)
		{
			throw new ArgumentException("A Sync run is currently in progress.", string.Empty);
		}
		ULS.SendTraceTag(299777u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateSyncConnectionCredentials :: enter: connectionName='{0}'", connectionName);
		if (proxy != null)
		{
			Guid defaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;
			using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
			{
				UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(proxy, defaultPartitionId);
				if (userProfileConfigManager != null)
				{
					ULS.SendTraceTag(299778u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateSyncConnectionCredentials :: Got UserProfileConfigManager");
					ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
					if (connectionManager != null)
					{
						Connection connection = connectionManager[connectionName];
						if (connection != null)
						{
							ULS.SendTraceTag(299779u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateSyncConnectionCredentials :: Found Connection");
							if (!NoILMUsed)
							{
								if (connection is ActiveDirectoryConnection activeDirectoryConnection)
								{
									ULS.SendTraceTag(299780u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateSyncConnectionCredentials :: Updating credentials.");
									activeDirectoryConnection._SetCredentials(connectionUserName, connectionPassword);
									activeDirectoryConnection.Update();
									result = true;
								}
							}
							else if (connection is ActiveDirectoryImportConnection activeDirectoryImportConnection)
							{
								ULS.SendTraceTag(1083528u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UpdateSyncConnectionCredentials :: Updating credentials.");
								activeDirectoryImportConnection.SetCredentials(activeDirectoryImportConnection.AccountDomain, connectionUserName, connectionPassword);
								result = true;
							}
						}
					}
				}
			}
		}
		ULS.SendTraceTag(1083529u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UpdateSyncConnectionCredentials :: return");
		return result;
	}

	private bool DoesTenantExist(Guid partitionId)
	{
		try
		{
			GetPartitionPropertiesCache().GetPartitionProperties(partitionId);
			return true;
		}
		catch (PartitionNotFoundException)
		{
			return false;
		}
	}

	internal void RemoveTenant(Guid rawPartitionId)
	{
		DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants);
		if (!DoesTenantExist(rawPartitionId))
		{
			ULS.SendTraceTag(6554268u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Partition [Id={0}] is not associated to profile application [Id={1}].", rawPartitionId, base.Id);
			throw new InvalidOperationException();
		}
		ULS.SendTraceTag(6554269u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removing partition [Id={0}] from profile application [Id={1}].", rawPartitionId, base.Id);
		TenantManager.Remove(rawPartitionId);
		ULS.SendTraceTag(6554270u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removed partition [Id={0}] from profile application [Id={1}].", rawPartitionId, base.Id);
	}

	private void ValidateDatabases()
	{
		ValidateDatabases(performCleanup: false);
	}

	public long ValidateDatabases(bool performCleanup)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			return 0L;
		}
		return SocialDataManager.ValidateUsers(this, performCleanup);
	}

	private void SynchronizeMIISAdminsList(Hashtable htPermittedUsers)
	{
		//IL_00f6: Unknown result type (might be due to invalid IL or missing references)
		//IL_00fd: Expected O, but got Unknown
		Hashtable hashtable = new Hashtable();
		Hashtable hashtable2 = new Hashtable();
		Hashtable hashtable3 = new Hashtable();
		foreach (string key in htPermittedUsers.Keys)
		{
			if (!usersWithPermissionToFIM.ContainsKey(key))
			{
				hashtable.Add(key, htPermittedUsers[key]);
			}
			else
			{
				hashtable3.Add(key, htPermittedUsers[key]);
			}
		}
		foreach (string key2 in usersWithPermissionToFIM.Keys)
		{
			if (!htPermittedUsers.ContainsKey(key2.ToLower()))
			{
				hashtable2.Add(key2.ToLower(), usersWithPermissionToFIM[key2]);
			}
		}
		if (hashtable.Count == 0 && hashtable2.Count == 0)
		{
			return;
		}
		ResourceManagementClient val = new ResourceManagementClient();
		val.InitializeSchemaManager();
		SchemaManager schemaManager = ResourceManagementClient.SchemaManager;
		List<Guid> list = new List<Guid>();
		bool flag = false;
		checked
		{
			foreach (string key3 in hashtable2.Keys)
			{
				string[] array = key3.Split('\\');
				int length = array.GetLength(0);
				if (length > 1)
				{
					string accountName = array[length - 1];
					_ = array[length - 2];
					UniqueIdentifier val2 = RemoveFIMUser(schemaManager, accountName);
					if (val2 != (UniqueIdentifier)null)
					{
						usersWithPermissionToFIM.Remove(key3);
						flag = true;
					}
				}
			}
			foreach (string key4 in hashtable.Keys)
			{
				string[] array2 = key4.Split('\\');
				int length2 = array2.GetLength(0);
				if (length2 > 1)
				{
					string accountName2 = array2[length2 - 1];
					string domain = array2[length2 - 2];
					byte[] array3 = (byte[])hashtable[key4];
					UniqueIdentifier val3 = UpdateFIMUser(schemaManager, key4, accountName2, domain, array3);
					if (val3 != (UniqueIdentifier)null)
					{
						list.Add(val3.GetGuid());
						usersWithPermissionToFIM.Add(key4, array3);
						flag = true;
					}
				}
			}
			foreach (string key5 in hashtable3.Keys)
			{
				string[] array4 = key5.Split('\\');
				int length3 = array4.GetLength(0);
				if (length3 > 1)
				{
					string accountName3 = array4[length3 - 1];
					string domain2 = array4[length3 - 2];
					byte[] userSid = (byte[])hashtable3[key5];
					UniqueIdentifier val4 = UpdateFIMUser(schemaManager, key5, accountName3, domain2, userSid);
					if (val4 != (UniqueIdentifier)null)
					{
						list.Add(val4.GetGuid());
					}
				}
			}
			if (flag)
			{
				Update();
				string setName = "Sync Configuration Administrators";
				UniqueIdentifier setUsers = UpdateFIMSetUsingExplicitMembers(schemaManager, setName, list);
				string policyName = "General workflow: Filter attribute validation for administrator";
				DeleteFilterPolicy(schemaManager, policyName);
				setName = "Management Agent Data Objects";
				string filterText = "/ma-data";
				UniqueIdentifier setTarget = UpdateFIMSetUsingFilter(schemaManager, setName, filterText);
				setName = "Metaverse Data Objects";
				filterText = "/mv-data";
				UniqueIdentifier setTarget2 = UpdateFIMSetUsingFilter(schemaManager, setName, filterText);
				policyName = "All Sync Configuration Administrators can update Management Agent Data Objects";
				UpdateFIMPolicyPolicy(schemaManager, policyName, setUsers, setTarget);
				policyName = "All Sync Configuration Administrators can update Metaverse Data Objects";
				UpdateFIMPolicyPolicy(schemaManager, policyName, setUsers, setTarget2);
			}
		}
	}

	private static void DeleteFilterPolicy(SchemaManager schemaManager, string policyName)
	{
		//IL_0061: Unknown result type (might be due to invalid IL or missing references)
		//IL_0068: Expected O, but got Unknown
		if (schemaManager != null)
		{
			ResourceTemplate val = schemaManager.CreateResourceTemplate("ManagementPolicyRule");
			val.SelectAttribute("ObjectID");
			string text = string.Format(CultureInfo.InvariantCulture, "/ManagementPolicyRule[DisplayName='{0}']", new object[1] { policyName });
			Resource[] array = val.FindResources(text);
			if (array.Length > 0)
			{
				UniqueIdentifier val2 = array[0]["ObjectID"].ReadValueAsReference();
				ResourceManager val3 = new ResourceManager(val2, CultureInfo.InvariantCulture);
				val3.DeleteResource();
			}
		}
	}

	private static UniqueIdentifier UpdateFIMUser(SchemaManager schemaManager, string userName, string accountName, string domain, byte[] userSid)
	{
		//IL_0067: Unknown result type (might be due to invalid IL or missing references)
		//IL_006e: Expected O, but got Unknown
		if (schemaManager == null)
		{
			return null;
		}
		ResourceTemplate val = schemaManager.CreateResourceTemplate("Person");
		val.SelectAttribute("ObjectID");
		string text = string.Format(CultureInfo.InvariantCulture, "/Person[AccountName='{0}']", new object[1] { accountName });
		Resource[] array = val.FindResources(text);
		UniqueIdentifier val2 = null;
		if (array.Length > 0)
		{
			val2 = array[0]["ObjectID"].ReadValueAsReference();
			ResourceManager val3 = new ResourceManager(val2, CultureInfo.InvariantCulture);
			val3["FirstName"].Value = userName;
			val3["DisplayName"].Value = userName;
			val3["MailNickname"].Value = accountName;
			val3["Domain"].Value = domain;
			val3["ObjectSID"].Value = userSid;
			val3.UpdateResource();
		}
		else
		{
			val["AccountName"].InitialValue = accountName;
			val["FirstName"].InitialValue = userName;
			val["DisplayName"].InitialValue = userName;
			val["MailNickname"].InitialValue = accountName;
			val["Domain"].InitialValue = domain;
			val["ObjectSID"].InitialValue = userSid;
			val2 = val.CreateResource();
		}
		return val2;
	}

	private static UniqueIdentifier RemoveFIMUser(SchemaManager schemaManager, string accountName)
	{
		//IL_0064: Unknown result type (might be due to invalid IL or missing references)
		//IL_006b: Expected O, but got Unknown
		if (schemaManager == null)
		{
			return null;
		}
		ResourceTemplate val = schemaManager.CreateResourceTemplate("Person");
		val.SelectAttribute("ObjectID");
		string text = string.Format(CultureInfo.InvariantCulture, "/Person[AccountName='{0}']", new object[1] { accountName });
		Resource[] array = val.FindResources(text);
		UniqueIdentifier val2 = null;
		if (array.Length > 0)
		{
			val2 = array[0]["ObjectID"].ReadValueAsReference();
			ResourceManager val3 = new ResourceManager(val2, CultureInfo.InvariantCulture);
			val3.DeleteResource();
		}
		return val2;
	}

	private static UniqueIdentifier UpdateFIMSetUsingFilter(SchemaManager schemaManager, string setName, string filterText)
	{
		//IL_0005: Unknown result type (might be due to invalid IL or missing references)
		//IL_000b: Expected O, but got Unknown
		if (schemaManager == null)
		{
			return null;
		}
		FilterType val = new FilterType();
		val.Dialect = "http://schemas.microsoft.com/2006/11/XPathFilterDialect";
		val.Text = filterText;
		string initialValue = null;
		using (StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture))
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(FilterType));
			xmlSerializer.Serialize(stringWriter, val);
			initialValue = stringWriter.ToString();
		}
		ResourceTemplate val2 = schemaManager.CreateResourceTemplate("Set");
		val2.SelectAttribute("ObjectID");
		string text = string.Format(CultureInfo.InvariantCulture, "/Set[DisplayName='{0}']", new object[1] { setName });
		Resource[] array = val2.FindResources(text);
		UniqueIdentifier val3 = null;
		if (array.Length > 0)
		{
			return array[0]["ObjectID"].ReadValueAsReference();
		}
		val2["DisplayName"].InitialValue = setName;
		val2["Description"].InitialValue = setName;
		val2["Filter"].InitialValue = initialValue;
		return val2.CreateResource();
	}

	private static UniqueIdentifier UpdateFIMSetUsingExplicitMembers(SchemaManager schemaManager, string setName, List<Guid> explicitMemberIdentifiers)
	{
		//IL_0062: Unknown result type (might be due to invalid IL or missing references)
		//IL_0069: Expected O, but got Unknown
		if (schemaManager == null)
		{
			return null;
		}
		ResourceTemplate val = schemaManager.CreateResourceTemplate("Set");
		val.SelectAttribute("ObjectID");
		string text = string.Format(CultureInfo.InvariantCulture, "/Set[DisplayName='{0}']", new object[1] { setName });
		Resource[] array = val.FindResources(text);
		UniqueIdentifier val2;
		if (array.Length > 0)
		{
			val2 = array[0]["ObjectID"].ReadValueAsReference();
			ResourceManager val3 = new ResourceManager(val2, CultureInfo.InvariantCulture);
			val3["DisplayName"].Value = setName;
			val3["Description"].Value = setName;
			val3["ExplicitMember"].Value = explicitMemberIdentifiers.ToArray();
			val3.UpdateResource();
		}
		else
		{
			val["ExplicitMember"].InitialValue = explicitMemberIdentifiers.ToArray();
			val["DisplayName"].InitialValue = setName;
			val["Description"].InitialValue = setName;
			val2 = val.CreateResource();
		}
		return val2;
	}

	private static UniqueIdentifier UpdateFIMPolicyPolicy(SchemaManager schemaManager, string policyName, UniqueIdentifier setUsers, UniqueIdentifier setTarget)
	{
		//IL_0065: Unknown result type (might be due to invalid IL or missing references)
		//IL_006c: Expected O, but got Unknown
		if (schemaManager == null)
		{
			return null;
		}
		ResourceTemplate val = schemaManager.CreateResourceTemplate("ManagementPolicyRule");
		val.SelectAttribute("ObjectID");
		string text = string.Format(CultureInfo.InvariantCulture, "/ManagementPolicyRule[DisplayName='{0}']", new object[1] { policyName });
		Resource[] array = val.FindResources(text);
		UniqueIdentifier val2;
		if (array.Length > 0)
		{
			val2 = array[0]["ObjectID"].ReadValueAsReference();
			ResourceManager val3 = new ResourceManager(val2, CultureInfo.InvariantCulture);
			val3["Description"].Value = policyName;
			val3["ActionParameter"].Value = "*";
			val3["ActionType"].Value = new string[6] { "Create", "Delete", "Read", "Add", "Remove", "Modify" };
			val3["ResourceCurrentSet"].Value = setTarget.GetGuid();
			val3["ResourceFinalSet"].Value = setTarget.GetGuid();
			val3["GrantRight"].Value = true;
			val3["PrincipalSet"].Value = setUsers.GetGuid();
			val3.UpdateResource();
		}
		else
		{
			val["DisplayName"].InitialValue = policyName;
			val["Description"].InitialValue = policyName;
			val["ActionParameter"].InitialValue = "*";
			val["ActionType"].InitialValue = new string[6] { "Create", "Delete", "Read", "Add", "Remove", "Modify" };
			val["PrincipalSet"].InitialValue = setUsers.GetGuid();
			val["ResourceCurrentSet"].InitialValue = setTarget.GetGuid();
			val["ResourceFinalSet"].InitialValue = setTarget.GetGuid();
			val["GrantRight"].InitialValue = true;
			val2 = val.CreateResource();
		}
		return val2;
	}

	internal Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetProperties(bool skipPartitionIds = false)
	{
		ULS.SendTraceTag(2402141u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging :: Begin UserProfileApplication.GetProperties");
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData profilePropertyData = new Microsoft.Office.Server.UserProfiles.ProfilePropertyData();
		profilePropertyData.ILMMachineName = ILMMachineName;
		profilePropertyData.IsIlmFullyConfigured = IsIlmFullyConfigured;
		profilePropertyData.UseOnlyPreferredDomainControllers = useOnlyPreferredDomainControllers;
		profilePropertyData.ProfileDatabaseConnectionString = ProfileDatabase.DatabaseConnectionString;
		profilePropertyData.UpaSchemaEnabled = ProfileDatabase.UpaSchemaEnabled;
		profilePropertyData.SocialDatabaseConnectionString = SocialDatabase.DatabaseConnectionString;
		profilePropertyData.ProfileStoreCollationId = DefaultCollationId;
		profilePropertyData.ProfileStoreLanguage = InstalledDefaultLanguage;
		profilePropertyData.ProfileDatabaseSchemaVersion = ProfileServiceVersion.ToString();
		profilePropertyData.ProfileDatabaseBackwardsCompatibleSchemaVersion = ProfileServiceBackwardsCompatibleVersion.ToString();
		profilePropertyData.SocialDatabaseSchemaVersion = SocialServiceVersion.ToString();
		profilePropertyData.SocialDatabaseBackwardsCompatibleSchemaVersion = SocialServiceBackwardsCompatibleVersion.ToString();
		profilePropertyData.PartitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(this);
		profilePropertyData.SerializedAdministratorAcl = SerializedAdministratorAcl;
		profilePropertyData.IsClaimProvider = IsClaimProvider;
		profilePropertyData.IgnoreIsActiveFlag = IgnoreIsActiveFlag;
		profilePropertyData.IsInitialDataPopulated = IsInitialDataPopulated;
		profilePropertyData.PerfmonInstanceHandle = PerfmonInstanceHandle;
		profilePropertyData.AppID = base.Id;
		profilePropertyData.AppStatus = Status;
		profilePropertyData.PartitionIDs = (skipPartitionIds ? null : PartitionIDs);
		profilePropertyData.IsUpscaleILMUsed = IsUpscaleILMUsed;
		profilePropertyData.NoILMUsed = NoILMUsed;
		profilePropertyData.IsUsersOnlyILMImport = IsUsersOnlyILMImport;
		profilePropertyData.IsCrossForestADImport = IsCrossForestADImport;
		profilePropertyData.ChangeJobSchedule = ChangeJobSchedule;
		profilePropertyData.SkipBDCImport = SkipBDCImport;
		profilePropertyData.NetBIOSDomainNamesEnabled = NetBIOSDomainNamesEnabled;
		profilePropertyData.SyncServiceInstanceId = SyncServiceInstanceId;
		profilePropertyData.IsSynchronizationRunning = false;
		profilePropertyData.FeedCacheTTLHours = FeedCacheTTLHours;
		profilePropertyData.FeedCacheLMTTTLDeltaHours = FeedCacheLastModifiedTimeTtlDeltaHours;
		profilePropertyData.Secret = Secret;
		profilePropertyData.DaysWorthOfEventsToKeep = DaysWorthOfEventsToKeep;
		profilePropertyData.PeopleFollowingLimit = PeopleFollowingLimit;
		profilePropertyData.DocumentsFollowingLimit = DocumentsFollowingLimit;
		profilePropertyData.SitesFollowingLimit = SitesFollowingLimit;
		profilePropertyData.DisableAddCommentWebService = DisableAddCommentWebService;
		profilePropertyData.DisableProfileCreationWebServicesForTenants = DisableProfileCreationWebServicesForTenants;
		profilePropertyData.SecTrimCacheEnabled = SecTrimCacheEnabled;
		profilePropertyData.SecTrimOptimizationsEnabled = SecTrimOptimizationsEnabled;
		profilePropertyData.SecTrimCacheMaxTTLMinutes = SecTrimCacheMaxCacheTTLMinutes;
		profilePropertyData.SecTrimCacheMaxNumberOfDataItems = SecTrimCacheMaxNumberOfDataItems;
		profilePropertyData.SecTrimCacheMaxRetryCount = SecTrimCacheMaxRetryCount;
		profilePropertyData.SecTrimCacheNonAuthoritativeAccessTTLMinutes = SecTrimCacheNonAuthoritativeAccessTTLMinutes;
		profilePropertyData.SecTrimCacheThrottledTTLMinutes = SecTrimCacheThrottledTTLMinutes;
		profilePropertyData.SecTrimMaxNumberOfSocialUrls = SecTrimMaxNumberOfSocialUrls;
		profilePropertyData.RemotePersonalSitePages = RemotePersonalSitePages;
		profilePropertyData.FeedCacheMaxPostLength = FeedCacheMaxPostLength;
		profilePropertyData.FeedCacheMaxPostMentions = FeedCacheMaxPostMentions;
		profilePropertyData.FeedCacheMaxPostTags = FeedCacheMaxPostTags;
		profilePropertyData.FeedCacheRefPostsAsync = FeedCacheRefPostsAsync;
		profilePropertyData.FeedCacheSPRequestsPerMention = FeedCacheSPRequestsPerMention;
		profilePropertyData.FeedCacheLookupTimeoutMs = FeedCacheLookupTimeoutMs;
		profilePropertyData.DisableProfilePictureMigration = DisableProfilePictureMigration;
		profilePropertyData.YammerEnabled = YammerEnabled;
		ULS.SendTraceTag(2402142u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging :: End UserProfileApplication.GetProperties");
		return profilePropertyData;
	}

	internal static DataTable GetTvpProfileExportItems()
	{
		DataTable dataTable = new DataTable("tvpProfileExportItems");
		DataColumn dataColumn = new DataColumn();
		dataColumn.DataType = typeof(Guid);
		dataColumn.ColumnName = "ItemId";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		dataColumn = new DataColumn();
		dataColumn.DataType = typeof(DateTime);
		dataColumn.ColumnName = "Expiration";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		dataColumn = new DataColumn();
		dataColumn.DataType = typeof(string);
		dataColumn.ColumnName = "ErrorMessage";
		dataColumn.ReadOnly = true;
		dataTable.Columns.Add(dataColumn);
		return dataTable;
	}

	internal void EnableActiveDirectoryImportJob()
	{
		PopulateActiveDirectoryImportPassPhrase();
		InstallJob(typeof(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob));
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job = GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
		if (job != null)
		{
			job.IsDisabled = false;
			job.Update();
		}
	}
}
