using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Contains collections of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityApplication" /> and <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects, and methods to generate feeds by getting existing instances of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityManager
{
	internal delegate string TagSerializer(string tag, ActivityTemplateVariable atv, ContentType ct, CultureInfo ci);

	internal const string PlaceholderAskMeAbout = "{AskMeAbout}";

	internal const string PlaceholderBlog = "{Blog}";

	internal const string PlaceholderContent = "{Content}";

	internal const string PlaceholderLink = "{Link}";

	internal const string PlaceholderMaximumRating = "{MaximumRating}";

	internal const string PlaceholderNote = "{Note}";

	internal const string PlaceholderNumberOfYears = "{NumberOfYears}";

	internal const string PlaceholderOwner = "{Owner}";

	internal const string PlaceholderRating = "{Rating}";

	internal const string PlaceholderTag = "{Tag}";

	internal const string PlaceholderTitle = "{Title}";

	private CultureInfo m_Culture = CultureInfo.CurrentUICulture;

	private Encoding m_Encoding = Encoding.UTF8;

	private SPServiceContext m_ServiceContext;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private Guid m_PartitionID = Guid.Empty;

	private UserProfileManager m_UPAManager;

	private UserProfile m_CurrentUserProfile;

	private string m_CurrentUserName = string.Empty;

	private long m_CurrentUserId = -1L;

	private string m_CurrentUserEmail = string.Empty;

	private string m_MySiteHostUrl = string.Empty;

	private bool m_UserInfoRetrieved;

	private bool m_UserNotFound;

	private bool m_AllowSchemaChanges;

	private bool m_IsCachedInUPAProxy;

	private int m_cacheVersion;

	private ActivityManager m_CachedActivityManager;

	private bool m_CompatibilityLevelNotSet = true;

	private bool m_TenantSiteHostCompatibilityLevel15OrGreater;

	private Dictionary<string, TagSerializer> m_TagHandlers = new Dictionary<string, TagSerializer>(StringComparer.OrdinalIgnoreCase);

	private DateTime m_MinEventTime = DateTime.UtcNow.Subtract(Limits.MAX_WindowIntoPast);

	private int m_MaxTimeToLiveSeconds = 1209600;

	private int m_MaxUsersPerGathererRun = 200;

	private int m_MaxEventsPerBatch = 1000;

	private int m_MaxEventsPerFeedJobRun = 100000;

	private int m_MaxBatchSizeWrite = 1000;

	private int m_MaxBatchSizeRead = 50;

	private int m_MaxRollupSize = 20;

	private Microsoft.Office.Server.ActivityFeed.FeedType m_FeedTypeToReturn = Microsoft.Office.Server.ActivityFeed.FeedType.Both;

	private ActivityApplicationsCollection m_ActivityApplicationsCollection;

	private ActivityTypesCollection m_ActivityTypesCollection;

	private ActivityPreferencesCollection m_ActivityPreferencesCollection;

	private Dictionary<string, List<SPSocialPostCreationData>> m_UserPosts;

	internal int CacheVersion
	{
		get
		{
			return m_cacheVersion;
		}
		set
		{
			m_cacheVersion = value;
		}
	}

	internal ActivityManager CachedActivityManager
	{
		get
		{
			if (m_IsCachedInUPAProxy)
			{
				return this;
			}
			if (m_CachedActivityManager == null)
			{
				m_CachedActivityManager = m_UPAProxy.GetActivityManager(m_PartitionID);
			}
			return m_CachedActivityManager;
		}
	}

	/// <summary>Gets the SPServiceContext object associated with this ActivityManager.</summary>
	public SPServiceContext ServiceContext => m_ServiceContext;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UPAProxy;

	public Guid PartitionID => m_PartitionID;

	/// <summary>Gets the UserProfileManager object associated with this ActivityManager.</summary>
	public UserProfileManager UserProfileManager => m_UPAManager;

	/// <summary>Gets a string representing the current user’s name.</summary>
	public string CurrentUserName
	{
		get
		{
			EnsureUserInfo();
			return m_CurrentUserName;
		}
	}

	/// <summary>Gets the record identifier associated with the current user’s user profile.</summary>
	public long CurrentUserId
	{
		get
		{
			EnsureUserInfo();
			return m_CurrentUserId;
		}
	}

	/// <summary>Gets a string representing the e-mail address of the current user.</summary>
	public string CurrentUserEmail
	{
		get
		{
			EnsureUserInfo();
			return m_CurrentUserEmail;
		}
	}

	internal UserProfile CurrentUser
	{
		get
		{
			EnsureUserInfo();
			return m_CurrentUserProfile;
		}
	}

	internal bool TenantSiteHostCompatibilityLevel15OrGreater
	{
		get
		{
			if (m_CompatibilityLevelNotSet)
			{
				SetTenantSiteHostCompatibilityLevel();
			}
			return m_TenantSiteHostCompatibilityLevel15OrGreater;
		}
	}

	/// <summary>Gets or sets the name of the culture associated with this ActivityManager.</summary>
	public string CultureName
	{
		get
		{
			if (m_Culture != null)
			{
				return m_Culture.Name;
			}
			return null;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_Culture = new CultureInfo(value);
			Thread.CurrentThread.CurrentUICulture = m_Culture;
		}
	}

	/// <summary>Gets or sets the specific culture associated with this ActivityManager.</summary>
	public CultureInfo CultureInfo
	{
		get
		{
			return m_Culture;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_Culture = value;
			Thread.CurrentThread.CurrentUICulture = m_Culture;
		}
	}

	/// <summary>Gets or sets the character encoding for this ActivityManager object.</summary>
	public Encoding Encoding
	{
		get
		{
			return m_Encoding;
		}
		set
		{
			m_Encoding = value;
		}
	}

	internal TagSerializer this[string tag]
	{
		get
		{
			if (m_TagHandlers.ContainsKey(tag))
			{
				return m_TagHandlers[tag];
			}
			return null;
		}
		set
		{
			m_TagHandlers[tag] = value;
		}
	}

	public DateTime MinEventTime
	{
		get
		{
			return m_MinEventTime;
		}
		set
		{
			if (value.CompareTo(DateTime.UtcNow.Subtract(Limits.MAX_WindowIntoPast)) < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MinEventTime = value;
		}
	}

	public int MaxTimeToLiveSeconds
	{
		get
		{
			return m_MaxTimeToLiveSeconds;
		}
		set
		{
			if (value > 1209600 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxTimeToLiveSeconds = value;
		}
	}

	public int MaxUsersPerGathererRun
	{
		get
		{
			return m_MaxUsersPerGathererRun;
		}
		set
		{
			if (value > 200 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxUsersPerGathererRun = value;
		}
	}

	/// <summary>Gets or sets the maximum number of events that can be returned by one database transaction.</summary>
	public int MaxEventsPerBatch
	{
		get
		{
			return m_MaxEventsPerBatch;
		}
		set
		{
			if (value > 1000 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxEventsPerBatch = value;
		}
	}

	/// <summary>Gets or sets a maximum number of events for each run of a feed job.</summary>
	public int MaxEventsPerFeedJobRun
	{
		get
		{
			return m_MaxEventsPerFeedJobRun;
		}
		set
		{
			if (value > 100000 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxEventsPerFeedJobRun = value;
		}
	}

	/// <summary>Gets or sets the maximum number of write operations that can be batched in one transaction.</summary>
	public int MaxBatchSizeWrite
	{
		get
		{
			return m_MaxBatchSizeWrite;
		}
		set
		{
			if (value > 1000 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxBatchSizeWrite = value;
		}
	}

	/// <summary>Gets or sets the maximum number of read operations that can be batched in one transaction.</summary>
	public int MaxBatchSizeRead
	{
		get
		{
			return m_MaxBatchSizeRead;
		}
		set
		{
			if (value > 200 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxBatchSizeRead = value;
		}
	}

	public int MaxRollupSize
	{
		get
		{
			return m_MaxRollupSize;
		}
		set
		{
			if (value > 20 || value <= 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_MaxRollupSize = value;
		}
	}

	internal Microsoft.Office.Server.ActivityFeed.FeedType FeedToGet
	{
		get
		{
			return m_FeedTypeToReturn;
		}
		set
		{
			m_FeedTypeToReturn = value;
		}
	}

	/// <summary>Gets a collection of ActivityApplication objects that are managed by this ActivityManager object. These ActivityApplication objects are used by gatherers to manage ActivityType objects and create ActivityTemplates objects.</summary>
	public ActivityApplicationsCollection ActivityApplications
	{
		get
		{
			ThrowIfNotAdmin();
			if (m_IsCachedInUPAProxy || m_AllowSchemaChanges)
			{
				if (m_ActivityApplicationsCollection == null)
				{
					m_ActivityApplicationsCollection = new ActivityApplicationsCollection(this);
				}
				return m_ActivityApplicationsCollection;
			}
			return CachedActivityManager.ActivityApplications;
		}
	}

	/// <summary>Gets a collection of ActivityType objects managed by this ActivityManager.</summary>
	public ActivityTypesCollection ActivityTypes
	{
		get
		{
			if (m_IsCachedInUPAProxy || m_AllowSchemaChanges)
			{
				if (m_ActivityTypesCollection == null)
				{
					m_ActivityTypesCollection = new ActivityTypesCollection(this, null);
				}
				return m_ActivityTypesCollection;
			}
			return CachedActivityManager.ActivityTypes;
		}
	}

	/// <summary>Gets a collection of ActivityPreference objects that represent the ActivityType preferences of the current user.</summary>
	public ActivityPreferencesCollection ActivityPreferences
	{
		get
		{
			if (m_ActivityPreferencesCollection == null)
			{
				m_ActivityPreferencesCollection = new ActivityPreferencesCollection(this);
			}
			return m_ActivityPreferencesCollection;
		}
	}

	internal bool IsAdmin => m_UPAProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);

	internal void Initialize()
	{
		if (m_UPAProxy == null || m_PartitionID.CompareTo(Guid.Empty) == 0)
		{
			throw new ActivityFeedException("ActivityManager state not set correctly before calling Initialize()!");
		}
		if (m_ServiceContext == null)
		{
			SPSiteSubscriptionIdentifier siteSubscriptionId = ((m_PartitionID != SPServiceApplicationUtilities.DefaultPartitionId) ? new SPSiteSubscriptionIdentifier(m_PartitionID) : SPSiteSubscriptionIdentifier.Default);
			m_ServiceContext = SPServiceContext.GetContext(m_UPAProxy.ServiceApplicationProxyGroup, siteSubscriptionId);
		}
		m_UPAManager = ProfileLoader.GetProfileLoader(m_ServiceContext).UserProfileManager;
		if (m_CurrentUserProfile != null && string.Compare(m_UPAManager.strCurrentAccountName, m_CurrentUserProfile["AccountName"].ToString(), StringComparison.OrdinalIgnoreCase) != 0)
		{
			m_CurrentUserProfile = null;
		}
		if (m_CurrentUserProfile != null)
		{
			CopyBasicUserInfo(m_CurrentUserProfile);
		}
		if (!TenantSiteHostCompatibilityLevel15OrGreater)
		{
			m_FeedTypeToReturn = Microsoft.Office.Server.ActivityFeed.FeedType.ActivityFeed;
		}
		else if (m_UPAProxy.GetMigrateO14ActivitiesEnabled(PartitionID))
		{
			m_FeedTypeToReturn = Microsoft.Office.Server.ActivityFeed.FeedType.Both;
		}
		else
		{
			m_FeedTypeToReturn = Microsoft.Office.Server.ActivityFeed.FeedType.Microfeed;
		}
		m_UserPosts = new Dictionary<string, List<SPSocialPostCreationData>>();
	}

	private void SetTenantSiteHostCompatibilityLevel()
	{
		m_CompatibilityLevelNotSet = false;
		m_TenantSiteHostCompatibilityLevel15OrGreater = false;
		m_MySiteHostUrl = m_UPAManager.MySiteHostUrl;
		if (!string.IsNullOrWhiteSpace(m_MySiteHostUrl))
		{
			using (new SPServiceContextScope(m_ServiceContext))
			{
				int mySiteHostCompatibilityLevel = m_UPAProxy.GetMySiteHostCompatibilityLevel(m_PartitionID);
				m_TenantSiteHostCompatibilityLevel15OrGreater = mySiteHostCompatibilityLevel >= 15;
			}
		}
	}

	/// <summary>Releases unmanaged resources used by this <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" />.</summary>
	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (disposing)
		{
			m_Culture = null;
			m_ServiceContext = null;
			m_UPAProxy = null;
			m_PartitionID = Guid.Empty;
			m_UPAManager = null;
			m_CurrentUserProfile = null;
			m_CurrentUserName = string.Empty;
			m_CurrentUserId = -1L;
			m_CurrentUserEmail = string.Empty;
			m_TagHandlers = null;
			if (m_ActivityApplicationsCollection != null)
			{
				m_ActivityApplicationsCollection.Clear();
			}
			m_ActivityApplicationsCollection = null;
			if (m_ActivityTypesCollection != null)
			{
				m_ActivityTypesCollection.Clear();
			}
			m_ActivityTypesCollection = null;
			if (m_ActivityPreferencesCollection != null)
			{
				m_ActivityPreferencesCollection.Clear();
			}
			m_ActivityPreferencesCollection = null;
		}
	}

	internal void Clear()
	{
		m_ActivityApplicationsCollection = null;
		m_ActivityTypesCollection = null;
		m_ActivityPreferencesCollection = null;
	}

	internal static ActivityManager GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		ActivityManager activityManager = new ActivityManager(userProfileApplicationProxy, partitionID);
		activityManager.m_IsCachedInUPAProxy = true;
		return activityManager;
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" /> class from the current <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	public ActivityManager()
		: this(null, SPServiceContext.Current)
	{
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" /> class from the current <see cref="T:Microsoft.SharePoint.SPServiceContext" /> and for the specified user.</summary>
	/// <param name="userProfile">The UserProfile object representing the user who will be treated as the current user for this ActivityManager.</param>
	public ActivityManager(UserProfile userProfile)
		: this(userProfile, SPServiceContext.Current)
	{
	}

	/// <summary>Creates an instance of the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" /> class from the specified <see cref="T:Microsoft.SharePoint.SPServiceContext" /> and for the specified user.</summary>
	/// <param name="userProfile">The UserProfile object representing the user who will be treated as the current user for this <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityManager" />.</param>
	/// <param name="serviceContext">The SPServiceContext that will be the default context for this ActivityManager.</param>
	public ActivityManager(UserProfile userProfile, SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		m_ServiceContext = serviceContext;
		m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_ServiceContext);
		m_PartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		m_CurrentUserProfile = userProfile;
		Initialize();
	}

	internal ActivityManager(Guid partitionID)
	{
		m_ServiceContext = SPServiceContext.Current;
		m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_ServiceContext);
		m_PartitionID = partitionID;
		Initialize();
	}

	internal ActivityManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UPAProxy = userProfileApplicationProxy;
		m_PartitionID = partitionID;
		Initialize();
	}

	internal ActivityManager(UserProfile userProfile, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UPAProxy = userProfileApplicationProxy;
		m_PartitionID = partitionID;
		m_CurrentUserProfile = userProfile;
		Initialize();
	}

	internal ActivityManager(SPServiceContext serviceContext, Guid partitionID)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		m_ServiceContext = serviceContext;
		m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_ServiceContext);
		m_PartitionID = partitionID;
		Initialize();
	}

	internal ActivityManager(SPServiceContext serviceContext, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_ServiceContext = serviceContext;
		m_UPAProxy = UserProfileApplicationProxy;
		m_PartitionID = partitionID;
		Initialize();
	}

	/// <summary>Implements copy-on-write behavior for collections inside this ActivityManager object, so that collections within the cached ActivityManager (stored in the User Profile Application) are not modified while any updates are being made.</summary>
	public bool PrepareToAllowSchemaChanges()
	{
		if (!IsAdmin)
		{
			return false;
		}
		m_AllowSchemaChanges = true;
		Clear();
		return true;
	}

	private void EnsureUserInfo()
	{
		try
		{
			if (m_CurrentUserProfile == null)
			{
				m_CurrentUserProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(m_UPAManager);
			}
			if (!m_UserInfoRetrieved && !m_UserNotFound && m_CurrentUserProfile != null)
			{
				CopyBasicUserInfo(m_CurrentUserProfile);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2495326u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Exception in ActivityManager.EnsureUserInfo(): Account Name : {0}, {1}", Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName(), ex.ToString());
		}
	}

	private void CopyBasicUserInfo(UserProfile userProfile)
	{
		if (userProfile == null)
		{
			throw new ArgumentNullException("userProfile");
		}
		m_CurrentUserName = ((userProfile != null) ? userProfile.DisplayName : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName());
		m_CurrentUserId = userProfile?.RecordId ?? (-1);
		m_CurrentUserEmail = TryGetEmailFromUserProfile(userProfile);
		m_UserInfoRetrieved = true;
	}

	private void CopyBasicUserInfo(MinimalPerson minp)
	{
		if (minp == null)
		{
			throw new ArgumentNullException("minp");
		}
		m_CurrentUserName = minp.AccountName;
		m_CurrentUserId = minp.RecordId;
		m_CurrentUserEmail = minp.Email;
		m_UserInfoRetrieved = true;
	}

	private void GetViewerAndPublisherInfo(string viewer, string publisher, out MinimalPerson viewerMinp, out MinimalPerson publisherMinp)
	{
		viewerMinp = null;
		publisherMinp = null;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetViewerPublisherInfo");
		sqlCommand.Parameters.Add("@partitionId", SqlDbType.UniqueIdentifier).Value = PartitionID;
		if (!string.IsNullOrEmpty(viewer))
		{
			sqlCommand.Parameters.Add("@viewer", SqlDbType.NVarChar, 400).Value = viewer;
		}
		if (!string.IsNullOrEmpty(publisher))
		{
			sqlCommand.Parameters.Add("@publisher", SqlDbType.NVarChar, 400).Value = publisher;
		}
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		if (sqlDataReader != null)
		{
			if (!string.IsNullOrEmpty(viewer) && sqlDataReader.Read())
			{
				viewerMinp = new MinimalPerson(PartitionID, sqlDataReader, colleagueInfoPresent: false);
			}
			if (!string.IsNullOrEmpty(publisher) && sqlDataReader.NextResult() && sqlDataReader.Read())
			{
				publisherMinp = new MinimalPerson(PartitionID, sqlDataReader, colleagueInfoPresent: false);
			}
		}
	}

	private MinimalPerson GetPublisherInfo(string publisher)
	{
		return GetPublisherInfo(publisher, viewerOptional: false);
	}

	private MinimalPerson GetPublisherInfo(string publisher, bool viewerOptional)
	{
		GetViewerAndPublisherInfo(m_UserInfoRetrieved ? null : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName(), publisher, out var viewerMinp, out var publisherMinp);
		if (publisherMinp == null)
		{
			throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
		}
		if (!m_UserInfoRetrieved && viewerMinp == null)
		{
			m_UserNotFound = true;
			if (!viewerOptional)
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
		}
		if (viewerMinp != null)
		{
			CopyBasicUserInfo(viewerMinp);
		}
		return publisherMinp;
	}

	private void EnsureViewerInfo()
	{
		if (!m_UserInfoRetrieved && !m_UserNotFound)
		{
			GetViewerAndPublisherInfo(m_UserInfoRetrieved ? null : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName(), null, out var viewerMinp, out var _);
			if (viewerMinp == null)
			{
				m_UserNotFound = true;
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
			CopyBasicUserInfo(viewerMinp);
		}
	}

	private long GetViewerEntityId()
	{
		EnsureViewerInfo();
		return m_CurrentUserId;
	}

	private long GetPublisherEntityId(string publisher)
	{
		MinimalPerson publisherInfo = GetPublisherInfo(publisher, viewerOptional: true);
		return publisherInfo.RecordId;
	}

	internal static string TryGetEmailFromUserProfile(UserProfile userProfile)
	{
		try
		{
			if (userProfile == null)
			{
				return string.Empty;
			}
			ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("WorkEmail");
			if (profileValueCollection != null)
			{
				return profileValueCollection.Value as string;
			}
			return string.Empty;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714911591u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityManager.TryGetEmailFromUserProfile(): {0}", ex);
			return string.Empty;
		}
	}

	internal SPSite GetMySiteHost()
	{
		try
		{
			string mySiteHostUrl = UserProfileManager.MySiteHostUrl;
			if (string.IsNullOrEmpty(mySiteHostUrl))
			{
				return null;
			}
			return new SPSite(mySiteHostUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718826606u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityManager.SetMySiteHostLanguage(): {0}. We'll use the default server language for gatherer.", ex);
			return null;
		}
	}

	internal void SetMySiteHostLanguage()
	{
		try
		{
			string mySiteHostUrl = UserProfileManager.MySiteHostUrl;
			if (string.IsNullOrEmpty(mySiteHostUrl))
			{
				return;
			}
			using SPSite sPSite = new SPSite(mySiteHostUrl);
			if (sPSite == null)
			{
				return;
			}
			using SPWeb sPWeb = sPSite.RootWeb;
			if (sPWeb != null)
			{
				CultureInfo = new CultureInfo(checked((int)sPWeb.Language));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1719021685u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityManager.SetMySiteHostLanguage(): {0}. We'll use the default server language for gatherer.", ex);
		}
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> containing all <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects associated with <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects that represent activity types that are in the current user’s preferences.</summary>
	public ActivityEventsCollection GetActivitiesForMe()
	{
		return GetActivitiesForMe(MinEventTime);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events that have occurred after a specified DateTime and associated with <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects that represent activity types that are in the current user's preferences.</summary>
	/// <param name="minEventTime">The time after which events in the collection were published.</param>
	public ActivityEventsCollection GetActivitiesForMe(DateTime minEventTime)
	{
		return GetActivitiesForMe(minEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, associated with <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects that represent activity types that are in the current user’s preferences.</summary>
	/// <param name="maxEvents">The maximum number of items in the collection.</param>
	public ActivityEventsCollection GetActivitiesForMe(int maxEvents)
	{
		return GetActivitiesForMe(MinEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, that have occurred after a specified DateTime and associated with <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects that represent activity types that are in the current user’s preferences.</summary>
	/// <param name="minEventTime">The time after which events in the collection were published.</param>
	/// <param name="maxEvents">The maximum number of items in the collection.</param>
	public ActivityEventsCollection GetActivitiesForMe(DateTime minEventTime, int maxEvents)
	{
		EnsureViewerInfo();
		return new ActivityEventsCollection(this, -1L, null, isPublished: false, minEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the specified user.</summary>
	/// <param name="userProfile">The UserProfile representing the user who has published the events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(UserProfile userProfile)
	{
		return GetActivitiesByUser(userProfile, MinEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the specified user that have been published after the specified DateTime.</summary>
	/// <param name="userProfile">The UserProfile object representing the user who has published the events in the collection.</param>
	/// <param name="minEventTime">The DateTime after which the events in the collection were published.</param>
	public ActivityEventsCollection GetActivitiesByUser(UserProfile userProfile, DateTime minEventTime)
	{
		return GetActivitiesByUser(userProfile, minEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, published by the specified user.</summary>
	/// <param name="userProfile">The UserProfile representing the user who has published the events in the collection.</param>
	/// <param name="maxEvents">The maximum number of events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(UserProfile userProfile, int maxEvents)
	{
		return GetActivitiesByUser(userProfile, MinEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events, up to a specified maximum number, published by the specified user that have been published after the specified DateTime.</summary>
	/// <param name="userProfile">The UserProfile object representing the user who has published the events in the collection.</param>
	/// <param name="minEventTime">The DateTime after which the events in the collection were published.</param>
	/// <param name="maxEvents">The maximum number of events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(UserProfile userProfile, DateTime minEventTime, int maxEvents)
	{
		if (userProfile == null)
		{
			throw new ArgumentNullException("userProfile");
		}
		EnsureViewerInfo();
		return GetActivitiesByUser(userProfile.RecordId, userProfile.AccountName, minEventTime, maxEvents);
	}

	internal ActivityEventsCollection GetActivitiesByUser(long publisherEntityId, string publisherAccountName, DateTime minEventTime, int maxEvents)
	{
		return new ActivityEventsCollection(this, publisherEntityId, publisherAccountName, isPublished: true, minEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the user with the specified name.</summary>
	/// <param name="publisher">A string that represents the name of the entity that has published the events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(string publisher)
	{
		return GetActivitiesByUser(publisher, MinEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the user with the specified name after a specified time.</summary>
	/// <param name="publisher">A string that represents the name of the entity that has published the events in the collection.</param>
	/// <param name="minEventTime">The DateTime after which all activity events in the collection have been published.s</param>
	public ActivityEventsCollection GetActivitiesByUser(string publisher, DateTime minEventTime)
	{
		return GetActivitiesByUser(publisher, minEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number.</summary>
	/// <param name="publisher">A string that represents the name of the entity that has published the events in the collection.</param>
	/// <param name="maxEvents">The maximum number of items in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(string publisher, int maxEvents)
	{
		return GetActivitiesByUser(publisher, MinEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, published by the user with the specified name after a specified time.</summary>
	/// <param name="publisher">A string that represents the name of the entity that has published the events in the collection.</param>
	/// <param name="minEventTime">The DateTime after which all activity events in the collection have been published.s</param>
	/// <param name="maxEvents">The maximum number of items in the collection.</param>
	public ActivityEventsCollection GetActivitiesByUser(string publisher, DateTime minEventTime, int maxEvents)
	{
		if (string.IsNullOrEmpty(publisher))
		{
			throw new ArgumentNullException("publisher");
		}
		long publisherEntityId = -1L;
		if (FeedToGet != Microsoft.Office.Server.ActivityFeed.FeedType.Microfeed)
		{
			publisherEntityId = GetPublisherEntityId(publisher);
		}
		return GetActivitiesByUser(publisherEntityId, publisher, minEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> containing all activity events published by the current user.</summary>
	public ActivityEventsCollection GetActivitiesByMe()
	{
		return GetActivitiesByMe(UserProfile.AllViewerRights, MinEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the current user that match the specified privacy level.</summary>
	/// <param name="asSeenBy">The privacy level that determines what social entities are allowed to view the activity events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByMe(Privacy asSeenBy)
	{
		return GetActivitiesByMe(asSeenBy, MinEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing all activity events published by the current user after a specified time.</summary>
	/// <param name="minEventTime">The DateTime object representing the date and time after which all activity events in the collection have been published.</param>
	public ActivityEventsCollection GetActivitiesByMe(DateTime minEventTime)
	{
		return GetActivitiesByMe(UserProfile.AllViewerRights, minEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> containing all activity events published by the current user that match the specified privacy level and that have occurred after the specified DateTime object.</summary>
	/// <param name="asSeenBy">The privacy level that determines what entities are allowed to view the activity events in the collection.</param>
	/// <param name="minEventTime">The DateTime after which all activity events in the collection have been published.</param>
	public ActivityEventsCollection GetActivitiesByMe(Privacy asSeenBy, DateTime minEventTime)
	{
		return GetActivitiesByMe(asSeenBy, minEventTime, -1);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, published by the current user that match the specified privacy level.</summary>
	/// <param name="asSeenBy">The privacy level that determines what entities are allowed to view the activity events in the collection.</param>
	/// <param name="maxEvents">The maximum number of events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByMe(Privacy asSeenBy, int maxEvents)
	{
		return GetActivitiesByMe(asSeenBy, MinEventTime, maxEvents);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEventsCollection" /> object containing activity events, up to a specified maximum number, published by the current user that match the specified privacy level and that have occurred after the specified DateTime object.</summary>
	/// <param name="asSeenBy">The privacy level that determines what entities are allowed to view the activity events in the collection.</param>
	/// <param name="minEventTime">The DateTime object after which all activity events in the collection have been published.</param>
	/// <param name="maxEvents">The maximum number of events in the collection.</param>
	public ActivityEventsCollection GetActivitiesByMe(Privacy asSeenBy, DateTime minEventTime, int maxEvents)
	{
		EnsureViewerInfo();
		return new ActivityEventsCollection(this, m_CurrentUserId, m_UPAManager.strCurrentAccountName, isPublished: true, minEventTime, maxEvents, (int)asSeenBy, fSkipSecurityTrim: true);
	}

	private ActivityEventsCollection GetActivitiesByMe(int asSeenBy, DateTime minEventTime, int maxEvents)
	{
		EnsureViewerInfo();
		return new ActivityEventsCollection(this, m_CurrentUserId, m_UPAManager.strCurrentAccountName, isPublished: true, minEventTime, maxEvents, asSeenBy, fSkipSecurityTrim: true);
	}

	internal void ThrowIfNotAdmin()
	{
		if (!IsAdmin)
		{
			throw new ActivityFeedPermissionDeniedException("Must be User Profile Administrator to perform this operation.");
		}
	}

	internal void ThrowIfNotAllowSchemaChanges()
	{
		if (!m_AllowSchemaChanges)
		{
			throw new ActivityFeedPermissionDeniedException("Must invoke PrepareToAllowSchemaChanges() before performing this operation.");
		}
	}

	internal void AddActivityEventToUsersSocialFeedPosts(string userName, SPSocialPostDefinitionData postDefinitionData)
	{
		try
		{
			SPSocialPostCreationData sPSocialPostCreationData = new SPSocialPostCreationData();
			sPSocialPostCreationData.DefinitionData = postDefinitionData;
			if (string.IsNullOrWhiteSpace(sPSocialPostCreationData.DefinitionData.Name))
			{
				return;
			}
			int num = 0;
			if (postDefinitionData.Items != null)
			{
				SPSocialPostDefinitionDataItem[] items = postDefinitionData.Items;
				foreach (SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem in items)
				{
					if (sPSocialPostDefinitionDataItem.ItemType == SPSocialPostDefinitionDataItemType.Document)
					{
						sPSocialPostCreationData.SecurityUris = new Uri[1] { sPSocialPostDefinitionDataItem.Uri };
						num = checked(num + 1);
					}
				}
			}
			if (num < 2)
			{
				if (!m_UserPosts.ContainsKey(userName))
				{
					m_UserPosts.Add(userName, new List<SPSocialPostCreationData>());
				}
				m_UserPosts[userName].Add(sPSocialPostCreationData);
				if (m_UserPosts.Count > 100)
				{
					PostUsersSocialFeedPosts();
				}
			}
			else
			{
				ULS.SendTraceTag(1372828u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.AddActivityEventToUsersSocialFeedPosts (Encountered a post with two or more document links), AccountName: {0}, PostDefinitionName: {1}.", userName, postDefinitionData.Name);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1372829u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.AddActivityEventToUsersSocialFeedPosts (creating a post), AccountName: {0}, PostDefinitionName: {1}, Exception: {2}.", userName, (postDefinitionData.Name != null) ? postDefinitionData.Name : string.Empty, ex.ToString());
		}
	}

	internal void PostUsersSocialFeedPosts()
	{
		if (m_UserPosts.Count <= 0)
		{
			return;
		}
		Dictionary<UserProfile, List<SPSocialPostCreationData>> filteredUserPostCollection = new Dictionary<UserProfile, List<SPSocialPostCreationData>>();
		List<string> list = new List<string>();
		foreach (string key in m_UserPosts.Keys)
		{
			list.Add(key);
		}
		long lFailedCount = 0L;
		List<UserProfile> bulkUserProfilesByAccount = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesByAccount(m_UPAManager, list, includeNullsForUnresolvableUsers: true, ref lFailedCount);
		foreach (UserProfile item in bulkUserProfilesByAccount)
		{
			if (item.IsPersonalSiteRemote)
			{
				ULS.SendTraceTag(2495327u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Skipping user with remote personal site: {0}", item.AccountName);
				continue;
			}
			List<SPSocialPostCreationData> list2 = new List<SPSocialPostCreationData>();
			foreach (SPSocialPostCreationData item2 in m_UserPosts[item.AccountName])
			{
				if (IsActivityEventTypePublic(item, item2.DefinitionData.Name))
				{
					list2.Add(item2);
				}
			}
			if (list2.Count > 0)
			{
				filteredUserPostCollection.Add(item, list2);
			}
		}
		try
		{
			if (filteredUserPostCollection.Count > 0)
			{
				using (new SPServiceContextScope(m_ServiceContext))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						ProcessUserPostCollection(filteredUserPostCollection);
					});
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1372830u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.PostUsersSocialFeedPosts (Making a post), Exception: {0}.", ex.ToString());
		}
		m_UserPosts.Clear();
	}

	private static bool IsActivityEventTypePublic(UserProfile userProfile, string postDefinition)
	{
		return postDefinition switch
		{
			"Microsoft.SharePoint.Microfeed.AskMeAboutPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.AskMeAboutUpdate), 
			"Microsoft.SharePoint.Microfeed.TagFollowingPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowTag), 
			"Microsoft.SharePoint.Microfeed.BirthdayPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.BirthdayCelebration), 
			"Microsoft.SharePoint.Microfeed.ContentRatingPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.RatingItem), 
			"Microsoft.SharePoint.Microfeed.ItemTaggedPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.TagItem), 
			"Microsoft.SharePoint.Microfeed.JobTitleChangePost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.JobTitleChange), 
			"Microsoft.SharePoint.Microfeed.NoteBoardPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.NoteBoardPost), 
			"Microsoft.SharePoint.Microfeed.WorkplaceAnniversaryPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.WorkplaceAnniversary), 
			"Microsoft.SharePoint.Microfeed.NewBlogPost" => userProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.BlogPost), 
			_ => false, 
		};
	}

	private void ProcessUserPostCollection(Dictionary<UserProfile, List<SPSocialPostCreationData>> userPosts)
	{
		if (userPosts == null)
		{
			return;
		}
		try
		{
			foreach (KeyValuePair<UserProfile, List<SPSocialPostCreationData>> userPost in userPosts)
			{
				UserProfile userProfile = userPost.Key;
				List<SPSocialPostCreationData> posts = userPost.Value;
				try
				{
					SPSocialFeedManager.S2SInvokeWithTrustedFeedManager("ProcessUserPost", userProfile, m_ServiceContext, delegate(Microsoft.Office.Server.Social.ISocialFeedManagerProxy feedMgr)
					{
						foreach (SPSocialPostCreationData item in posts)
						{
							try
							{
								feedMgr.ProxyCreatePost(null, item);
							}
							catch (Exception ex3)
							{
								ULS.SendTraceTag(2368226u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.ProcessUserPostCollection (Making a post), AccountName:{{0}}, Post Definition :{{1}}, Exception: {{2}}.", userProfile.AccountName, item.DefinitionData.Name, ex3.ToString());
							}
						}
					});
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2368227u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ActivityManager.ProcessUserPostCollection (Setting Current User), AccountName:{{0}}, Exception: {{1}}.", userProfile.AccountName, ex.ToString());
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2495328u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "ActivityManager.ProcessUserPostCollection. Exception : {0}.", ex2.ToString());
		}
	}
}
