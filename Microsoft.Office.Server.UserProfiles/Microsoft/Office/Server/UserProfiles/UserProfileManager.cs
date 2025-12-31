using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>A collection of UserProfile objects used to access user profile data. To access a specific user profile, call the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class to create a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object and retrieve the corresponding data from the user profile database.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileManager : ProfileManagerBase
{
	private bool m_bIsWindowsAuth = true;

	private bool m_bIsClaimsAuth;

	private string m_strCurrentAccountName = string.Empty;

	private Guid m_gCurrentAccountGuid = Guid.Empty;

	private SPSiteSubscription m_siteSubscription;

	private readonly string[] propertiesToFetchFromActiveDirectoryToVerifyUPN = new string[3] { "displayName", "msOnline-UserPrincipalName", "userPrincipalName" };

	private MemberGroupManager m_MemberGroupManager;

	private string m_mySiteHostUrl;

	internal string strCurrentAccountName
	{
		get
		{
			if (string.IsNullOrEmpty(m_strCurrentAccountName))
			{
				m_strCurrentAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
			}
			return m_strCurrentAccountName;
		}
	}

	internal bool IsWindowsAuth => m_bIsWindowsAuth;

	internal bool IsClaimsAuth => m_bIsClaimsAuth;

	internal Guid gCurrentAccountGuid
	{
		get
		{
			if (m_gCurrentAccountGuid == Guid.Empty)
			{
				try
				{
					m_gCurrentAccountGuid = GetGuid(null, strCurrentAccountName, requireValues: false);
				}
				catch
				{
					m_gCurrentAccountGuid = Guid.Empty;
				}
			}
			return m_gCurrentAccountGuid;
		}
	}

	internal SPSiteSubscription SiteSubscription
	{
		get
		{
			if (m_siteSubscription == null)
			{
				if (SPContext.Current != null && SPContext.Current.SiteSubscription != null && SPContext.Current.SiteSubscription.Id.Id == base.PartitionID)
				{
					m_siteSubscription = SPContext.Current.SiteSubscription;
				}
				else
				{
					SPSiteSubscriptionIdentifier sPSiteSubscriptionIdentifier = new SPSiteSubscriptionIdentifier(base.PartitionID);
					m_siteSubscription = SPFarm.Local.SiteSubscriptions[sPSiteSubscriptionIdentifier];
				}
			}
			return m_siteSubscription;
		}
	}

	internal bool PersonalSiteRegionalPlacement
	{
		get
		{
			if (ServerApplication.IsSPO && Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.XGeoOneDriveRegionalPlacement, base.PartitionID))
			{
				return SiteSubscription.HasMultipleTenantInstances();
			}
			return false;
		}
	}

	private Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration PersonalSiteConfiguration => base.UserProfileApplicationProxy.GetPersonalSiteConfiguration(base.PartitionID);

	public SPSchedule UserProfileChangeJobSchedule
	{
		get
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs16"));
			}
			return base.UserProfileApplicationProxy.UserProfileChangeJobSchedule;
		}
		set
		{
			SPUtility.ValidateFormDigest();
			Microsoft.Office.Server.UserProfiles.UserProfileChangeJob userProfileChangeJob = GetUserProfileChangeJob();
			userProfileChangeJob.Schedule = value;
			userProfileChangeJob.Update();
		}
	}

	private Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplicationProxy.UserProfileApplication;
			if (userProfileApplication == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfileApplicationNotRunningOnCurrentFarm"));
			}
			return userProfileApplication;
		}
	}

	/// <summary>Gets or sets a value determining whether to force explicit use or explicit non-use of user profile data for the purpose of providing claims.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Nullable`1" />
	/// .</returns>
	public bool? IsClaimProvider
	{
		get
		{
			return base.UserProfileApplicationProxy.IsClaimProvider;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileApplication;
			userProfileApplication.IsClaimProvider = value;
			userProfileApplication.Update();
		}
	}

	/// <summary>Gets or sets a list of users who will be added as readers on new personal sites.</summary>
	public string PersonalSiteReaders
	{
		get
		{
			return PersonalSiteConfiguration.PersonalSiteReaders;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = PersonalSiteConfiguration;
			personalSiteConfiguration.CommitPersonalSiteSettings(MySiteHostUrl, personalSiteConfiguration.PersonalSiteInclusion, personalSiteConfiguration.PersonalSiteFormat, value, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
		}
	}

	/// <summary>Gets or sets the naming format for personal sites (for example, domain_username or username).</summary>
	public SiteNameFormat PersonalSiteFormat
	{
		get
		{
			return PersonalSiteConfiguration.PersonalSiteFormat;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = PersonalSiteConfiguration;
			personalSiteConfiguration.CommitPersonalSiteSettings(MySiteHostUrl, personalSiteConfiguration.PersonalSiteInclusion, value, personalSiteConfiguration.PersonalSiteReaders, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
		}
	}

	public string PersonalSiteInclusion
	{
		get
		{
			return PersonalSiteConfiguration.PersonalSiteInclusion;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = PersonalSiteConfiguration;
			personalSiteConfiguration.CommitPersonalSiteSettings(MySiteHostUrl, value, personalSiteConfiguration.PersonalSiteFormat, personalSiteConfiguration.PersonalSiteReaders, personalSiteConfiguration.IsPersonalSiteMultipleLanguage);
		}
	}

	/// <summary>Gets or sets a value indicating whether personal sites can be created in multiple languages.</summary>
	public bool IsPersonalSiteMultipleLanguage
	{
		get
		{
			return PersonalSiteConfiguration.IsPersonalSiteMultipleLanguage;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = PersonalSiteConfiguration;
			personalSiteConfiguration.CommitPersonalSiteSettings(MySiteHostUrl, personalSiteConfiguration.PersonalSiteInclusion, personalSiteConfiguration.PersonalSiteFormat, personalSiteConfiguration.PersonalSiteReaders, value);
		}
	}

	/// <summary>Gets or sets the URL to the site which hosts MySites for the current context.</summary>
	public string MySiteHostUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_mySiteHostUrl))
			{
				m_mySiteHostUrl = base.UserProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, base.PartitionID);
			}
			return m_mySiteHostUrl;
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			base.UserProfileApplicationProxy.SetMySitePortalUrl(value, base.PartitionID);
		}
	}

	public int MySiteHostCompatibilityLevel => base.UserProfileApplicationProxy.GetMySiteHostCompatibilityLevel(base.PartitionID);

	public bool MySiteHostMicrofeedEnabled => base.UserProfileApplicationProxy.MySiteHostMicrofeedEnabled(base.PartitionID);

	/// <summary>Gets or sets the name of the e-mail sender name for MySites in the current context.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string MySiteEmailSenderName
	{
		get
		{
			return base.UserProfileApplicationProxy.GetMySiteEmailSenderName(base.PartitionID);
		}
		set
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGroupManager_cs1"));
			}
			base.UserProfileApplicationProxy.SetMySiteEmailSenderName(value, base.PartitionID);
		}
	}

	/// <summary>Gets the total number of user profiles contained in the database.</summary>
	public override long Count
	{
		get
		{
			if (!base.IsProfileAdmin)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs18"));
			}
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetProfileCount");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				sqlDataReader.Read();
				return Convert.ToInt64((int)sqlDataReader["CountTrack"]);
			}
			catch
			{
				return 0L;
			}
		}
	}

	/// <summary>Gets a list of global personal site locations</summary>
	public GlobalPersonalSitesListSyncedListLoader GlobalPersonalSitesList => GlobalPersonalSitesListSyncedListLoader.Get(base.UserProfileApplicationProxy, base.PartitionID);

	/// <summary>Gets a list of personalization sites for the current context.</summary>
	public PersonalizationLinksSyncedListLoader PersonalizationLinksList => PersonalizationLinksSyncedListLoader.Get(base.UserProfileApplicationProxy, base.PartitionID);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" />class.</summary>
	public UserProfileManager()
		: this(SPServiceContext.Current, IgnoreUserPrivacy: false, backwardCompatible: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class.</summary>
	/// <param name="IgnoreUserPrivacy">When this parameter is true, administrators can load and access complete user records for any user profile objects. When this parameter is true, administrators work as regular users and can load only trimmed profile information based on the user profile’s privacy setting.</param>
	public UserProfileManager(bool IgnoreUserPrivacy)
		: this(SPServiceContext.Current, IgnoreUserPrivacy, backwardCompatible: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified server context.</summary>
	/// <param name="serverContext">..</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileManager(ServerContext serverContext)
		: this(serverContext?.ServiceContext, IgnoreUserPrivacy: false, backwardCompatible: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified server context.</summary>
	/// <param name="serverContext">..</param>
	/// <param name="IgnoreUserPrivacy">When this parameter is true, administrators can load and access complete user records for any user profile objects. When this parameter is true, administrators work as regular users and can load only trimmed profile information based on the user profile’s privacy setting.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileManager(ServerContext serverContext, bool IgnoreUserPrivacy)
		: this(serverContext?.ServiceContext, IgnoreUserPrivacy, backwardCompatible: false)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified server context.</summary>
	/// <param name="serverContext">..</param>
	/// <param name="IgnoreUserPrivacy">When this parameter is true, administrators can load and access complete user records for any user profile objects. When this parameter is true, administrators work as regular users and can load only trimmed profile information based on the user profile’s privacy setting.</param>
	/// <param name="backwardCompatible">This value is true by default. If this value is true, all user profile properties are initialized for users who are administrators.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileManager(ServerContext serverContext, bool IgnoreUserPrivacy, bool backwardCompatible)
		: this(serverContext?.ServiceContext, IgnoreUserPrivacy, backwardCompatible)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified service context.</summary>
	/// <param name="serviceContext"></param>
	public UserProfileManager(SPServiceContext serviceContext)
		: this(serviceContext, IgnoreUserPrivacy: false, backwardCompatible: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified service context.</summary>
	/// <param name="serviceContext"></param>
	/// <param name="IgnoreUserPrivacy">When this parameter is true, administrators can load and access complete user records for any user profile objects. When this parameter is true, administrators work as regular users and can load only trimmed profile information based on the user profile’s privacy setting.</param>
	public UserProfileManager(SPServiceContext serviceContext, bool IgnoreUserPrivacy)
		: this(serviceContext, IgnoreUserPrivacy, backwardCompatible: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> class for the specified service context.</summary>
	/// <param name="serviceContext"></param>
	/// <param name="IgnoreUserPrivacy">When this parameter is true, administrators can load and access complete user records for any user profile objects. When this parameter is true, administrators work as regular users and can load only trimmed profile information based on the user profile’s privacy setting.</param>
	/// <param name="backwardCompatible">This value is true by default. If this value is true, all user profile properties are initialized for users who are administrators.</param>
	public UserProfileManager(SPServiceContext serviceContext, bool IgnoreUserPrivacy, bool backwardCompatible)
		: base(serviceContext, IgnoreUserPrivacy)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidateAppCanRead();
		if (backwardCompatible && !IgnoreUserPrivacy && base.IsProfileAdmin)
		{
			IgnoreUserPrivacy = true;
		}
		if (IgnoreUserPrivacy && !base.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs0"));
		}
		m_bIsWindowsAuth = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsWindowsAuth();
		m_bIsClaimsAuth = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsClaimsAuth();
		m_bIgnorePrivacy = IgnoreUserPrivacy;
	}

	internal UserProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: this(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy: false)
	{
	}

	internal UserProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool IgnoreUserPrivacy)
		: this(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy, isWithinProfileSync: false)
	{
	}

	internal UserProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool IgnoreUserPrivacy, bool isWithinProfileSync)
		: this(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy, isWithinProfileSync, assumeProfileAdmin: false)
	{
	}

	internal UserProfileManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool IgnoreUserPrivacy, bool isWithinProfileSync, bool assumeProfileAdmin)
		: base(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy, isWithinProfileSync)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidateAppCanRead();
		if (IgnoreUserPrivacy && !assumeProfileAdmin && !base.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs0"));
		}
		m_bIsWindowsAuth = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsWindowsAuth();
		m_bIsClaimsAuth = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsClaimsAuth();
	}

	private Guid GetGuid(byte[] bSID, string strAccountName, bool requireValues)
	{
		Guid empty = Guid.Empty;
		if (bSID == null && strAccountName == null)
		{
			throw new ArgumentNullException("bSID and strAccountName");
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetUserGUID");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 200).Value = ((bSID == null) ? GetAccountNameNormalized(strAccountName) : null);
		sqlCommand.Parameters.Add("@SID", SqlDbType.VarBinary, 512).Value = bSID;
		sqlCommand.Parameters.Add("@RequireValues", SqlDbType.Bit).Value = (requireValues ? 1 : 0);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@GUID", SqlDbType.UniqueIdentifier);
		sqlParameter.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869052273u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.GetGuid() Exception: {0}", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs1"));
		}
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			return (Guid)sqlParameter.Value;
		}
		throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfileManager_cs2"));
	}

	private string GetAccountNameNormalized(string strAccountName)
	{
		try
		{
			if (SPClaimProviderManager.IsEncodedClaim(strAccountName))
			{
				strAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(strAccountName);
				return strAccountName;
			}
			if (IsWindowsAuth && strAccountName.IndexOf("\\") < 0)
			{
				byte[] sidFromAccount = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(base.UserProfileApplicationProxy, base.PartitionID, strAccountName, isWindowsAccount: true);
				string accountFromSid = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetAccountFromSid(sidFromAccount);
				strAccountName = accountFromSid;
			}
		}
		catch
		{
		}
		return strAccountName;
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object for the specified GUID.</summary>
	/// <returns>   that represents a user profile.</returns>
	/// <param name="guid">The unique identifier.</param>
	public UserProfile GetUserProfile(Guid guid)
	{
		return new UserProfile(this, guid);
	}

	internal UserProfile GetUserProfile(Guid guid, bool loadFullProfile, bool loadColleagueRecordIds = false)
	{
		return new UserProfile(this, guid, loadFullProfile, loadColleagueRecordIds);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object for the specified account name.</summary>
	/// <returns>   that represents a user profile.</returns>
	/// <param name="strAccountName">The account name of the user profile.</param>
	public UserProfile GetUserProfile(string strAccountName)
	{
		return GetUserProfile(strAccountName, doNotResolveToMasterAccount: false);
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" />
	/// .</returns>
	/// <param name="strAccountName"></param>
	/// <param name="doNotResolveToMasterAccount"></param>
	public UserProfile GetUserProfile(string strAccountName, bool doNotResolveToMasterAccount)
	{
		return GetUserProfile(strAccountName, doNotResolveToMasterAccount, loadFullProfile: false);
	}

	internal UserProfile GetUserProfile(string strAccountName, bool doNotResolveToMasterAccount, bool loadFullProfile, bool loadColleagueRecordIds = false, bool bPlaceHolder = false)
	{
		if (strAccountName == null)
		{
			throw new ArgumentNullException("strAccountName");
		}
		strAccountName = GetAccountNameNormalized(strAccountName);
		return new UserProfile(this, strAccountName, doNotResolveToMasterAccount, forceUserIsSelf: false, loadFullProfile, loadColleagueRecordIds, null, bPlaceHolder);
	}

	internal UserProfile GetUserProfileByEmail(string strEmail, bool doNotResolveToMasterAccount, bool loadFullProfile, bool loadColleagueRecordIds = false)
	{
		if (strEmail == null)
		{
			throw new ArgumentNullException("strEmail");
		}
		return new UserProfile(this, null, doNotResolveToMasterAccount, forceUserIsSelf: false, loadFullProfile, loadColleagueRecordIds, strEmail);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object for the specified SID in byte[] format.</summary>
	/// <returns>   that represents the user profile for the specified  in byte[] format.</returns>
	/// <param name="rgbySID">The SID of the user profile.</param>
	public UserProfile GetUserProfile(byte[] rgbySID)
	{
		return GetUserProfile(rgbySID, loadFullProfile: false);
	}

	internal UserProfile GetUserProfile(byte[] rgbySID, bool loadFullProfile, bool loadColleagueRecordIds = false)
	{
		if (rgbySID == null)
		{
			throw new ArgumentNullException("rgbySID");
		}
		return new UserProfile(this, rgbySID, loadFullProfile, loadColleagueRecordIds);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object for the specified record identifier.</summary>
	/// <param name="recordId">..</param>
	public UserProfile GetUserProfile(long recordId)
	{
		if (recordId < 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileManager_cs5"), "recordId");
		}
		return new UserProfile(this, recordId);
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" />
	/// .</returns>
	/// <param name="recordId"></param>
	/// <param name="doNotResolveToMasterAccount"></param>
	public UserProfile GetUserProfile(long recordId, bool doNotResolveToMasterAccount)
	{
		return GetUserProfile(recordId, doNotResolveToMasterAccount, loadFullProfile: false);
	}

	internal UserProfile GetUserProfile(long recordId, bool doNotResolveToMasterAccount, bool loadFullProfile)
	{
		if (recordId < 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileManager_cs5"), "recordId");
		}
		return new UserProfile(this, recordId, doNotResolveToMasterAccount, loadFullProfile);
	}

	/// <summary>Gets the user profile with the specified record identifier.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileBase" />
	/// .</returns>
	/// <param name="recordId"></param>
	public override ProfileBase GetProfile(long recordId)
	{
		return GetUserProfile(recordId);
	}

	/// <summary>Removes the specified user profile from the database.</summary>
	/// <param name="profile"></param>
	public override void RemoveProfile(ProfileBase profile)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		RemoveUserProfileBase(profile.ID, bBypassCanary: true);
	}

	internal override ProfileBase GetSafeProfile(SqlDataReader dr)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(this, dr);
	}

	internal ProfileBase[] BulkGetSafeProfiles(SqlDataReader dr)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.BulkGetSafeUserProfiles(this, dr);
	}

	internal override void PopulateProfiles(SqlDataReader dr, List<ProfileBase> profiles)
	{
		profiles.AddRange(BulkGetSafeProfiles(dr));
	}

	internal static string GetFormattedUserNameFromClaim(string strClaimIDVal, string strClaimProviderIDVal, string strClaimProviderType)
	{
		SPOriginalIssuerType sPOriginalIssuerType = SPOriginalIssuerType.Windows;
		if (string.IsNullOrEmpty(strClaimIDVal))
		{
			throw new ArgumentNullException("strClaimIDVal");
		}
		if (string.IsNullOrEmpty(strClaimProviderType))
		{
			throw new ArgumentNullException("strClaimProviderType");
		}
		if (string.Compare(strClaimProviderType, ClaimsProviderConstants.Windows, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sPOriginalIssuerType = SPOriginalIssuerType.Windows;
		}
		else if (string.Compare(strClaimProviderType, ClaimsProviderConstants.Trusted, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sPOriginalIssuerType = SPOriginalIssuerType.TrustedProvider;
		}
		else
		{
			if (string.Compare(strClaimProviderType, ClaimsProviderConstants.Forms, StringComparison.OrdinalIgnoreCase) != 0)
			{
				throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileManager_cs29"), new object[1] { strClaimProviderType }));
			}
			sPOriginalIssuerType = SPOriginalIssuerType.Forms;
		}
		SPClaim claim = SPClaimProviderManager.CreateUserClaim(strClaimIDVal, sPOriginalIssuerType, strClaimProviderIDVal);
		return SPClaimProviderManager.Local.EncodeClaim(claim);
	}

	internal UserProfile GetUserProfileFromClaim(string strClaimIDVal, string strClaimProviderIDVal, string strClaimProviderType)
	{
		if (string.IsNullOrEmpty(strClaimIDVal))
		{
			throw new ArgumentException("Expecting valid ClaimID in list of properties");
		}
		if (string.IsNullOrEmpty(strClaimProviderType))
		{
			throw new ArgumentNullException("strClaimProviderType");
		}
		string formattedUserNameFromClaim = GetFormattedUserNameFromClaim(strClaimIDVal, strClaimProviderIDVal, strClaimProviderType);
		return GetUserProfile(formattedUserNameFromClaim);
	}

	internal override ProfileBase CreateProfileWithBulkProperties(long importExportId, string strAccountName, Hashtable properties)
	{
		properties.Remove("AccountName");
		string text = strAccountName;
		if (!(properties["SPS-ClaimID"] is List<object> { Count: not 0 } list))
		{
			IList<object> list2 = properties["SPO-IsSPO"] as IList<object>;
			bool flag = false;
			if (list2 != null && list2.Count == 1 && list2[0] is bool)
			{
				flag = (bool)list2[0];
			}
			if (flag)
			{
				string text2 = ((!(properties["ADGuid"] is List<object> { Count: 1 } list3)) ? "NOT PRESENT" : ((!(list3[0] is byte[] b)) ? "NO VALUE" : new Guid(b).ToString()));
				string text3 = string.Format(CultureInfo.InvariantCulture, "Warning: IsSharePointOnlineObject is true, but no ClaimID. Skipping profile (AccountName '{0}', ADGuid '{1}').", new object[2] { strAccountName, text2 });
				ULS.SendTraceTag(6111707u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text3);
				throw new ProfileCreationIgnoredException(text3);
			}
		}
		else if (list.Count == 1)
		{
			if (!properties.Contains("SPS-ClaimProviderType"))
			{
				throw new UserProfileException(StringResourceManager.GetString(LocStringId.Exception_UserProfileManager_cs28));
			}
			string text4 = (string)list[0];
			if (string.IsNullOrEmpty(text4))
			{
				throw new ArgumentException("UserProfileManager::CreateProfileWithBulkProperties: Expecting valid ClaimID in list of properties");
			}
			string strClaimProviderIDVal = null;
			if (properties["SPS-ClaimProviderID"] is List<object> { Count: >0 } list4)
			{
				strClaimProviderIDVal = (string)list4[0];
			}
			string text5 = null;
			if (properties["SPS-ClaimProviderType"] is List<object> { Count: >0 } list5)
			{
				text5 = (string)list5[0];
			}
			if (string.IsNullOrEmpty(text5))
			{
				throw new ArgumentException("UserProfileManager::CreateProfileWithBulkProperties: Expecting valid ClaimProviderType in list of properties");
			}
			if (string.Compare(text5, ClaimsProviderConstants.Windows, StringComparison.OrdinalIgnoreCase) != 0)
			{
				text = GetFormattedUserNameFromClaim(text4, strClaimProviderIDVal, text5);
			}
		}
		bool flag2 = false;
		if (properties["FilterOutUserCreation"] is IList<object> { Count: >0 } list6)
		{
			flag2 = (bool)list6[0];
		}
		if (flag2)
		{
			try
			{
				return UserProfile.GetOrCreateUserProfileForImport(this, text, properties, allowCreation: false);
			}
			catch (UserNotFoundException ex)
			{
				string text6 = "UserProfileManager::CreateProfileWithBulkProperties: Warning: FilterOutUserCreation is skipping account name = '" + text + "', since the profile does not exist. Error: " + ex;
				ULS.SendTraceTag(2420897u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, text6);
				throw new ProfileCreationIgnoredException(text6, ex);
			}
			catch (NotSupportedException ex2)
			{
				string text7 = "UserProfileManager::CreateProfileWithBulkProperties: Warning: FilterOutUserCreation is skipping account name = '" + text + "', since the operation is not supported. Error: " + ex2;
				ULS.SendTraceTag(2420898u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, text7);
				throw new ProfileCreationIgnoredException(text7, ex2);
			}
		}
		return UserProfile.GetOrCreateUserProfileForImport(this, text, properties, allowCreation: true);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object of the current user or creates one if the <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object does not already exist.</summary>
	/// <returns>  that represents the user profile of the current user.</returns>
	/// <param name="bCreateIfNotExist">true if a user profile is created because it does not already exist in the user profile database; otherwise, false.</param>
	public UserProfile GetUserProfile(bool bCreateIfNotExist)
	{
		return GetUserProfile(bCreateIfNotExist, loadFullProfile: false);
	}

	internal UserProfile GetUserProfile(bool bCreateIfNotExist, bool loadFullProfile)
	{
		return GetUserProfile(bCreateIfNotExist, loadFullProfile, loadColleagueRecordIds: false);
	}

	internal UserProfile GetUserProfile(bool bCreateIfNotExist, bool loadFullProfile, bool loadColleagueRecordIds, bool bPlaceHolder = false)
	{
		string scenarioName = "UPA_GetUserProfile";
		uint startTag = TaggingUtilities.ReserveTag(6046016u);
		uint successTag = TaggingUtilities.ReserveTag(6046017u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6046018u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		using (new SPMonitoredScope("UserProfileManager.GetUserProfile"))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Engagement, dictionary);
			string text = strCurrentAccountName;
			try
			{
				UserProfile result = new UserProfile(this, text, doNotResolveToMasterAccount: false, forceUserIsSelf: true, loadFullProfile, loadColleagueRecordIds, null, bPlaceHolder);
				sPReliabilityMonitor.Success();
				return result;
			}
			catch (UserNotFoundException)
			{
			}
			SPAppRequestContext sPAppRequestContext = (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UPAAllowsAppProfilesNotExistingInSpods, base.PartitionID) ? SPAppRequestContext.Current : null);
			bool flag;
			if (sPAppRequestContext != null && sPAppRequestContext.IsAppOnlyRequest)
			{
				ULS.SendTraceTag(8762187u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileManager::GetUserProfile: app-only request, will not check if profile exists in SPODS.");
				flag = false;
			}
			else
			{
				bool flag2 = SPClaimProviderManager.IsEncodedClaim(text) && base.UserProfileApplicationProxy.NoILMUsed && ServerApplication.IsSPO;
				bool flag3 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, base.PartitionID);
				flag = flag2 && flag3;
			}
			string preferredName = null;
			string properAccountName = text;
			byte[] array = null;
			if (!flag)
			{
				ULS.SendTraceTag(6046019u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetUserProfile: profile with requested UPN '{0}' does not exist in UPA.", text);
				if (!bCreateIfNotExist)
				{
					string text2 = StringResourceManager.GetString("Exception_UserProfileManager_cs6");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046020u), "GetUserProfile: profile with requested UPN '" + text + "' does not exist in UPA.  Exception thrown: UserNotFoundException(" + text2 + ")", dictionary);
					throw new UserNotFoundException(text2);
				}
			}
			else
			{
				ULS.SendTraceTag(6046021u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetUserProfile: profile with requested UPN '{0}' does not exist in UPA. Will now check if it exists in AD.", text);
				try
				{
					using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSiteSubscriptionId(base.PartitionID), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
					{
						array = SPUtility.GetBinaryUserId(text);
					}
					ULS.SendTraceTag(6046022u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetUserProfile: user's SID is '{0}'", BitConverter.ToString(array));
				}
				catch (Exception ex2)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046023u), string.Concat("GetUserProfile: Could not determine SID for user '", text, "'. Exception caught: ", ex2, ". Exception thrown: UserNotFoundException(Could not determine user's SID.)"), dictionary);
					ULS.SendTraceTag(6046024u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager::GetUserProfile: Could not determine SID for user {0}. Exception: {1}", text, ex2);
					throw new UserNotFoundException("Could not determine user's SID.", ex2);
				}
				if (!GetPreferredNameAndUPNFromAD(array, out var preferredName2, out var properAccountName2))
				{
					try
					{
						UserProfile result2 = new UserProfile(this, array, loadFullProfile, loadColleagueRecordIds, forceIsSelf: true);
						sPReliabilityMonitor.Success();
						return result2;
					}
					catch (UserNotFoundException ex3)
					{
						string text3 = "User '" + text + "' doesn't exist in UPA by UPN or SID, and user with this SID was not found in AD.";
						dictionary.Add("SID", BitConverter.ToString(array));
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046025u), string.Concat("GetUserProfile: Exception caught: ", ex3, ". Exception thrown: UserNotFoundException(", text3, ")"), dictionary);
						throw new UserNotFoundException(text3, ex3);
					}
				}
				if (!string.Equals(properAccountName2, text, StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(6046026u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetUserProfile: UPN in AD ('{0}') differs from the one the user logged on with ('{1}'). Will treat AD as the authoritative source if a profile for this user already exists in UPA.", properAccountName2, text);
				}
				preferredName = preferredName2;
				properAccountName = properAccountName2;
			}
			UserProfile userProfile = UserProfile.GetOrCreateUserProfile(this, array, text, preferredName, forceIsSelf: true);
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				userProfile.ChangeAccountNameIfDifferent(properAccountName, fullMigration: false);
			});
			sPReliabilityMonitor.Success();
			return userProfile;
		}
	}

	private bool GetPreferredNameAndUPNFromAD(byte[] upaSid, out string preferredName, out string properAccountName)
	{
		SPClaim sPClaim;
		ResultPropertyCollection entityProperties;
		try
		{
			string text = SPUtility.TryGetStringFromBinaryUserId(upaSid, out var _);
			ULS.SendTraceTag(6046027u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: user's SID string is '{0}'", text);
			sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
			text = sPClaim.Value;
			text = text.Remove(text.IndexOf('@'));
			ULS.SendTraceTag(6046028u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: user's WindowsLiveNetId is '{0}'", text);
			string text2 = string.Format(CultureInfo.InvariantCulture, "({0}={1})", new object[2] { "msOnline-WindowsLiveNetId", text });
			using DirectoryEntry directoryEntry = GetDirectoryEntryForCurrentPartition();
			if (directoryEntry == null)
			{
				ULS.SendTraceTag(6046029u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager::GetPreferredNameAndUPNFromAD: Will not attempt to retrieve user's (AD query: '{0}') properties from AD because a DirectoryEntry could not be found for the current partition '{1}'", text2, base.PartitionID);
				entityProperties = null;
			}
			else
			{
				ULS.SendTraceTag(6046030u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: Will now retrieve user's (AD query: '{0}') properties from AD", text2);
				Microsoft.Office.Server.UserProfiles.DS.QueryADForFirstResult(directoryEntry, text2, propertiesToFetchFromActiveDirectoryToVerifyUPN, out entityProperties);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6046031u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager::GetPreferredNameAndUPNFromAD: Could not query AD for user existance. Exception: {0}", ex2);
			throw new UserNotFoundException("Unable to check user existance in AD.", ex2);
		}
		if (entityProperties == null)
		{
			preferredName = null;
			properAccountName = null;
			return false;
		}
		try
		{
			preferredName = Microsoft.Office.Server.UserProfiles.DS.GetFirstPropValue<string>(entityProperties, "displayName");
			ULS.SendTraceTag(6046032u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: preferred name from AD is '{0}'", preferredName);
			properAccountName = ReadUPNValueFromDSProps(entityProperties);
			ULS.SendTraceTag(6046033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: UPN from AD is '{0}'", properAccountName);
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			string issuerIdentifier = SPOriginalIssuers.GetIssuerIdentifier(sPClaim.OriginalIssuer);
			SPClaim claim = SPClaimProviderManager.CreateUserClaim(properAccountName, issuerType, issuerIdentifier);
			properAccountName = SPClaimProviderManager.Local.EncodeClaim(claim);
			ULS.SendTraceTag(6046034u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager::GetPreferredNameAndUPNFromAD: claims-decorated UPN from AD is '{0}'", properAccountName);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6046035u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager::GetPreferredNameAndUPNFromAD: Could not check user properties retrieved from AD. Exception: {0}", ex3);
			throw new UserNotFoundException("Unable to check user properties in AD.", ex3);
		}
		return true;
	}

	private static string ReadUPNValueFromDSProps(ResultPropertyCollection objProps)
	{
		string firstPropValue = Microsoft.Office.Server.UserProfiles.DS.GetFirstPropValue<string>(objProps, "msOnline-UserPrincipalName");
		if (!string.IsNullOrEmpty(firstPropValue))
		{
			return firstPropValue;
		}
		return Microsoft.Office.Server.UserProfiles.DS.GetFirstPropValue<string>(objProps, "userPrincipalName");
	}

	private DirectoryEntry GetDirectoryEntryForCurrentPartition()
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping.GetDCFromPartitionID(base.UserProfileApplicationProxy, base.PartitionID, considerOnlyEdu: false, out var _, out var dcName, out var _);
		if (string.IsNullOrEmpty(dcName))
		{
			ULS.SendTraceTag(6046036u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager::GetDirectoryEntryForCurrentPartition: GetDCFromPartitionID found no DC for PartitionID '{0}'", base.PartitionID);
			return null;
		}
		return new DirectoryEntry("LDAP://" + dcName);
	}

	internal UserProfile GetUserProfileByEmail(string email)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetUserProfileByEmail(this, email);
	}

	internal UserProfile GetUserProfileByPropertyValue(string propertyName, object propertyVal)
	{
		long num = -1L;
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (propertyVal == null)
		{
			throw new ArgumentNullException("propertyVal");
		}
		if (string.Compare(propertyName, "RecordId", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfile((long)propertyVal);
		}
		if (string.Compare(propertyName, "AccountName", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfile((string)propertyVal);
		}
		if (string.Compare(propertyName, "WorkEmail", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfileByEmail((string)propertyVal);
		}
		if (string.Compare(propertyName, "SPS-SipAddress", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfileByEmail((string)propertyVal);
		}
		if (string.Compare(propertyName, "UserProfile_GUID", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfile((Guid)propertyVal);
		}
		if (string.Compare(propertyName, "SID", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return GetUserProfile((byte[])propertyVal);
		}
		using (new Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter(PCID.ProfilesLoadedFromDatabaseByPropertyValue, PCID.AverageLoadTimeProfileFromDatabase, PCID.BaseAverageLoadTimeProfileFromDatabase))
		{
			try
			{
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_GetUserProfileByPropertyValue");
				sqlCommand.Parameters.Add(new SqlParameter("@partitionID", base.PartitionID));
				sqlCommand.Parameters.Add(new SqlParameter("@propertyName", propertyName));
				SqlParameter sqlParameter = new SqlParameter("@propertyVal", SqlDbType.Variant);
				sqlParameter.Value = propertyVal;
				sqlCommand.Parameters.Add(sqlParameter);
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int ordinal = sqlDataReader.GetOrdinal("RecordID");
				while (sqlDataReader.Read())
				{
					if (!sqlDataReader.IsDBNull(ordinal))
					{
						if (num != -1)
						{
							Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailRequest();
							throw new DuplicateEntryException("GetUserProfileByPropertyValue: Multiple User Profiles found with propertyName '" + propertyName + "' of specified value");
						}
						num = sqlDataReader.GetInt64(ordinal);
					}
				}
			}
			catch (SqlException ex)
			{
				Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailRequest();
				ULS.SendTraceTag(7119059u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetUserProfileByPropertyValue(): {1}.", GetType(), ex);
				throw;
			}
		}
		if (num == -1)
		{
			throw new UserNotFoundException("GetUserProfileByPropertyValue: No User Profile found with propertyName '" + propertyName + "' of specified value");
		}
		return GetUserProfile(num);
	}

	internal long GetUserProfileRecordId()
	{
		UserProfile userProfileByAccount = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetUserProfileByAccount(this, strCurrentAccountName);
		if (userProfileByAccount == null)
		{
			throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfileManager_cs6"));
		}
		return userProfileByAccount.RecordId;
	}

	/// <summary>Removes the user profile, quick links, and alert data from the user profile database for the specified account name.</summary>
	/// <param name="strAccountName">The account name for the user profile to be deleted from the user profile database.</param>
	public void RemoveUserProfile(string strAccountName)
	{
		if (strAccountName == null)
		{
			throw new ArgumentNullException("strAccountName");
		}
		RemoveUserProfile(GetGuid(null, strAccountName, requireValues: false));
	}

	/// <summary>Removes the user profile, quick links, and alert data from the user profile database for the specified GUID.</summary>
	/// <param name="guidDelete">The unique identifier for the user profile to be deleted from the user profile database.</param>
	public void RemoveUserProfile(Guid guidDelete)
	{
		if (!base.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs7"));
		}
		RemoveUserProfileBase(guidDelete);
	}

	internal void RemoveUserProfileBase(Guid guidDelete)
	{
		RemoveUserProfileBase(guidDelete, bBypassCanary: false);
	}

	internal void RemoveUserProfileBase(Guid? guidDelete, bool bBypassCanary)
	{
		if (!bBypassCanary)
		{
			SPUtility.ValidateFormDigest();
		}
		if (guidDelete.HasValue)
		{
			RemoveProfilePictures(guidDelete.Value);
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveUser");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (guidDelete.HasValue)
		{
			sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = guidDelete;
		}
		sqlCommand.Parameters.Add("returnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		int num2;
		try
		{
			object obj = null;
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader.Read())
				{
					obj = sqlDataReader[0];
					int num = 1;
					while (sqlDataReader.Read())
					{
						num = checked(num + 1);
					}
					if (num > 1)
					{
						ULS.SendTraceTag(6325134u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RemoveUserProfileBase: 1 PUID record expected to be returned from the db. {0} received.", num);
					}
				}
				else
				{
					ULS.SendTraceTag(6325135u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RemoveUserProfileBase: 1 PUID record expected to be returned from the db. None received.");
				}
			}
			num2 = (int)sqlCommand.Parameters["returnValue"].Value;
			byte[] array = obj as byte[];
			string text;
			if (obj == null)
			{
				text = "UNKNOWN";
				ULS.SendTraceTag(6325136u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager.RemoveUserProfileBase: User's PUID was not returned from the db.");
			}
			else if (obj == DBNull.Value)
			{
				text = "UNKNOWN";
				ULS.SendTraceTag(6325137u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RemoveUserProfileBase: User's PUID returned from the db was null.");
			}
			else if (array == null)
			{
				text = "UNKNOWN";
				ULS.SendTraceTag(6325138u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RemoveUserProfileBase: User's PUID returned from the db was not binary.");
			}
			else
			{
				text = SPUtility.TryGetStringFromBinaryUserId(array, out var ex);
				if (ex != null)
				{
					text = "UNKNOWN";
					ULS.SendTraceTag(6046037u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileManager.RemoveUserProfileBase: Unable to retrieve user's PUID: {0}", ex);
				}
			}
			if (num2 == 0)
			{
				ULS.SendTraceTag(6046038u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager.RemoveUserProfileBase: User profile (ID '{0}', PUID '{1}') removed from UPA.", guidDelete.HasValue ? guidDelete.ToString() : "NULL", text);
			}
		}
		catch (SqlException ex2)
		{
			ULS.SendTraceTag(1869052278u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.RemoveUserProfileBase() Exception: {0}", ex2);
			if (ex2.Number == 3906)
			{
				throw new UserProfileDatabaseReadOnlyException();
			}
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs8"));
		}
		if (num2 == 1)
		{
			ULS.SendTraceTag(1869052279u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager.RemoveUserProfileBase() tried to delete user '{0}', but the user was not found.", guidDelete);
			throw new RemoveUserFailedException(StringResourceManager.GetString("Exception_UserProfileManager_cs9"));
		}
	}

	internal void RemoveProfilePictures(Guid guid)
	{
		try
		{
			GetUserProfile(guid)?.RemoveProfilePictures();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1701340209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager.RemoveProfilePictures() exception while deleting profile pictures of '{0}': {1}", guid, ex);
		}
	}

	/// <summary>Creates a user profile.</summary>
	/// <returns>  that represents a user profile.</returns>
	public UserProfile CreateUserProfile()
	{
		return CreateUserProfile(strCurrentAccountName);
	}

	/// <summary>Creates a user profile with the specified account name.</summary>
	/// <returns>  that represents a user profile with the specified account name.</returns>
	/// <param name="strAccountName">The account name of the user profile.</param>
	public UserProfile CreateUserProfile(string strAccountName)
	{
		return CreateUserProfile(strAccountName, null);
	}

	/// <summary>Creates a user profile with the specified account name and preferred name.</summary>
	/// <returns>  that represents a user profile with the specified account name and preferred name.</returns>
	/// <param name="strAccountName">The account name of the user profile.</param>
	/// <param name="strPreferredName">The preferred name of the user profile.</param>
	public UserProfile CreateUserProfile(string strAccountName, string strPreferredName)
	{
		if (strAccountName == null)
		{
			throw new ArgumentNullException("strAccountName");
		}
		if (base.PartitionID == SPServiceApplicationUtilities.DefaultPartitionId && SPServiceApplicationProxyUtilities.GetPartitionOptions(base.UserProfileApplicationProxy) != SPPartitionOptions.UnPartitioned)
		{
			ULS.SendTraceTag(1702327352u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileManager.CreateUserProfile was asked to add a user to the default partition of a hosted app, which is not allowed!");
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs27"));
		}
		strAccountName = GetAccountNameNormalized(strAccountName);
		if (strPreferredName != null)
		{
			strPreferredName = strPreferredName.Trim();
		}
		if (!base.IsProfileAdmin)
		{
			bool flag = true;
			if (StringSupport.StringCompareInvariantCulture(strAccountName, strCurrentAccountName, ignoreCase: true) == 0)
			{
				flag = !base.UserProfileApplicationProxy.CheckUserAccess(base.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures) && !base.UserProfileApplicationProxy.CheckUserAccess(base.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite) && !base.UserProfileApplicationProxy.CheckUserAccess(base.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing);
			}
			if (flag)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs10"));
			}
		}
		if (UserExists(strAccountName))
		{
			throw new UserExistsException(StringResourceManager.GetString("Exception_UserProfileManager_cs11"));
		}
		UserProfile orCreateUserProfile = UserProfile.GetOrCreateUserProfile(this, strAccountName, strPreferredName, forceIsSelf: false);
		orCreateUserProfile.ChangeAccountNameIfDifferent(strAccountName, fullMigration: false);
		return orCreateUserProfile;
	}

	/// <summary>Returns a value indicating whether the user for a specified account name has a user profile.</summary>
	/// <returns>Boolean true if the user for the specified account name has a user profile; otherwise, false.</returns>
	/// <param name="strAccountName">The account name for the user profile.</param>
	public bool UserExists(string strAccountName)
	{
		if (string.IsNullOrEmpty(strAccountName))
		{
			if (strAccountName == null)
			{
				throw new ArgumentNullException("strAccountName");
			}
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileManager_cs12"), "strAccountName");
		}
		try
		{
			if (strAccountName == strCurrentAccountName)
			{
				return gCurrentAccountGuid != Guid.Empty;
			}
			return GetGuid(null, strAccountName, requireValues: true) != Guid.Empty;
		}
		catch (UserNotFoundException)
		{
		}
		return false;
	}

	public IDictionary<string, Guid?> GetUserDirectoryIds(IList<string> upns)
	{
		if (upns == null || upns.Count == 0)
		{
			return new Dictionary<string, Guid?>(0);
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_LookupUserDirectoryIds");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		AddUpnsParameter(sqlCommand, upns);
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (!sqlDataReader.HasRows)
			{
				return new Dictionary<string, Guid?>(0);
			}
			Dictionary<string, Guid?> dictionary = new Dictionary<string, Guid?>(StringComparer.OrdinalIgnoreCase);
			int ordinal = sqlDataReader.GetOrdinal("UPN");
			int ordinal2 = sqlDataReader.GetOrdinal("DirectoryId");
			while (sqlDataReader.Read())
			{
				try
				{
					string key = sqlDataReader.GetString(ordinal);
					Guid? value = ((!sqlDataReader.IsDBNull(ordinal2)) ? new Guid?(sqlDataReader.GetGuid(ordinal2)) : ((Guid?)null));
					dictionary.Add(key, value);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(6689352u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager(PartitionID {0})::GetUserDirectoryIds - Skipping a result entry. Exception: {1}", base.PartitionID, ex);
				}
			}
			return dictionary;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6689353u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileManager(PartitionID {0})::GetUserDirectoryIds - Failed to look up Directory Ids. Exception: {1}", base.PartitionID, ex2);
			throw new FailedToLookupDirectoryIdsException(ex2);
		}
	}

	private static void AddUpnsParameter(SqlCommand sqlCmd, IList<string> upns)
	{
		DataTable dataTable = new DataTable();
		dataTable.Columns.Add(new DataColumn("Value", typeof(string)));
		DataTable dataTable2 = dataTable;
		sqlCmd.Parameters.Add("@UpnTable", SqlDbType.Structured).Value = dataTable2;
		foreach (string upn in upns)
		{
			DataRow dataRow = dataTable2.NewRow();
			dataRow[0] = upn;
			dataTable2.Rows.Add(dataRow);
		}
	}

	/// <summary>Gets the privacy policy for the current context.</summary>
	public PrivacyPolicyManager GetPrivacyPolicy()
	{
		return base.UserProfileApplicationProxy.GetPrivacyPolicyManager(base.PartitionID);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroupManager" /> for the current context.</summary>
	public MemberGroupManager GetMemberGroups()
	{
		if (m_MemberGroupManager == null)
		{
			m_MemberGroupManager = new MemberGroupManager(this);
		}
		return m_MemberGroupManager;
	}

	/// <summary>Returns all changes made to a user’s profile.</summary>
	public override UserProfileChangeCollection GetChanges()
	{
		UserProfileChangeQuery changeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		return GetChanges(changeQuery);
	}

	/// <summary>Returns changes made to a user’s profile from a specific location in the change logs that is represented by the specified change token.</summary>
	/// <param name="changeToken">..</param>
	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		UserProfileChangeQuery userProfileChangeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		userProfileChangeQuery.ChangeTokenStart = changeToken;
		return GetChanges(userProfileChangeQuery);
	}

	/// <summary>Returns changes made to a user’s profile that are defined by the specified change query.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeCollection" />
	/// .</returns>
	/// <param name="changeQuery">A change query representing the requested types of changes and the location of the changes in the change log.</param>
	public override UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery)
	{
		if (!base.IgnoreUserPrivacy)
		{
			if (base.IsProfileAdmin)
			{
				throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfileManager_cs14"));
			}
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs15"));
		}
		return ProfileBase.GetChanges(this, UserProfile.AllViewerRights, changeQuery);
	}

	internal Microsoft.Office.Server.UserProfiles.UserProfileChangeJob GetUserProfileChangeJob()
	{
		if (!base.IsProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs16"));
		}
		Microsoft.Office.Server.UserProfiles.UserProfileChangeJob job = UserProfileApplication.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileChangeJob>();
		if (job != null)
		{
			return job;
		}
		throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs17"));
	}

	public static string GetStringSinglePropertyValueForUser(SPServiceContext serviceContext, string propertyName, string accountName)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (accountName == null)
		{
			throw new ArgumentNullException("accountName");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new InvalidOperationException();
		}
		if (string.IsNullOrEmpty(accountName))
		{
			throw new InvalidOperationException();
		}
		UserProfileManager userProfileManager = new UserProfileManager(serviceContext);
		UserProfile userProfile = userProfileManager.GetUserProfile(accountName);
		if (userProfile != null)
		{
			ProfileSubtypeProperty propertyByName = userProfile.Properties.GetPropertyByName(propertyName);
			if (propertyByName != null)
			{
				if (propertyByName.CoreProperty.IsMultivalued)
				{
					throw new InvalidOperationException();
				}
				switch (propertyByName.CoreProperty.Type)
				{
				default:
					throw new InvalidOperationException();
				case "string (Single Value)":
				case "string":
					break;
				}
				UserProfileValueCollection userProfileValueCollection = userProfile[propertyName];
				if (userProfileValueCollection != null)
				{
					return (string)userProfileValueCollection.Value;
				}
			}
		}
		return null;
	}

	public List<Leader> GetLeaders()
	{
		CommonUtility.ConfirmNotNull(base.UserProfileApplicationProxy, "UserProfileApplicationProxy");
		base.UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);
		List<Leader> list = new List<Leader>();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetLeaders");
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		CommonUtility.ConfirmNotNull(profileDatabaseSqlSession, "UserProfileApplicationProxy.ProfileDBSqlSession");
		using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		int ordinal = sqlDataReader.GetOrdinal("UserName");
		int ordinal2 = sqlDataReader.GetOrdinal("ProfileUserName");
		int ordinal3 = sqlDataReader.GetOrdinal("ProfileManager");
		int ordinal4 = sqlDataReader.GetOrdinal("ReportCount");
		while (sqlDataReader.Read())
		{
			string text = sqlDataReader[ordinal] as string;
			string value = sqlDataReader[ordinal2] as string;
			string text2 = sqlDataReader[ordinal3] as string;
			int reportCount = 0;
			object obj = sqlDataReader[ordinal4];
			if (obj != null && obj != DBNull.Value)
			{
				reportCount = (int)obj;
			}
			Leader item = new Leader(text, !string.IsNullOrEmpty(value) && text2 == null, text2, reportCount);
			ULS.SendTraceTag(296607u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found leader '{0}' in partition '{1}'", text, base.PartitionID);
			list.Add(item);
		}
		return list;
	}

	public void AddLeader(string accountName)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("ParamNotNullOrEmpty"), "accountName");
		}
		SPUtility.ValidateFormDigest();
		CommonUtility.ConfirmNotNull(base.UserProfileApplicationProxy, "UserProfileApplicationProxy");
		base.UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);
		ULS.SendTraceTag(296608u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempting to add leader '{0}' to partition '{1}'", accountName, base.PartitionID);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_AddLeader");
			SqlParameter sqlParameter = new SqlParameter("@ReturnValue", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add(sqlParameter);
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@NTName", SqlDbType.Text).Value = accountName;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			CommonUtility.ConfirmNotNull(profileDatabaseSqlSession, "UserProfileApplicationProxy.ProfileDBSqlSession");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			switch ((int)sqlParameter.Value)
			{
			case 1:
				ULS.SendTraceTag(296609u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leader '{0}' already exists in partition '{1}'", accountName, base.PartitionID);
				throw new DuplicateEntryException(string.Format(CultureInfo.InvariantCulture, "Failed. User '{0}' is already a leader.", new object[1] { accountName }));
			case 2:
				ULS.SendTraceTag(296610u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Account '{0}' dose not have a profile in partition '{1}'.", accountName, base.PartitionID);
				throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, "Failed. User '{0}' does not exist.", new object[1] { accountName }));
			case 3:
				ULS.SendTraceTag(296611u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Account '{0}' has a non null manager in partition '{1}'.", accountName, base.PartitionID);
				throw new AccountNotValidatedException(string.Format(CultureInfo.InvariantCulture, "Failed. User '{0}' has a manager.", new object[1] { accountName }));
			}
		}
		ULS.SendTraceTag(296640u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leader '{0}' added to partition '{1}'", accountName, base.PartitionID);
	}

	public void RemoveLeader(string accountName)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString("ParamNotNullOrEmpty"), "accountName");
		}
		SPUtility.ValidateFormDigest();
		CommonUtility.ConfirmNotNull(base.UserProfileApplicationProxy, "UserProfileApplicationProxy");
		base.UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);
		ULS.SendTraceTag(296641u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempting to remove leader '{0}' from partition '{1}'", accountName, base.PartitionID);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_RemoveLeader");
			SqlParameter sqlParameter = new SqlParameter("@ReturnValue", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add(sqlParameter);
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@NTName", SqlDbType.Text).Value = accountName;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			CommonUtility.ConfirmNotNull(profileDatabaseSqlSession, "UserProfileApplicationProxy.ProfileDBSqlSession");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			int num = (int)sqlParameter.Value;
			if (num == 1)
			{
				ULS.SendTraceTag(296642u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leader '{0}' does not exist in partition '{1}'", accountName, base.PartitionID);
				throw new RemoveUserFailedException(string.Format(CultureInfo.InvariantCulture, "Failed. User '{0}' is not a leader.", new object[1] { accountName }));
			}
		}
		ULS.SendTraceTag(296643u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leader '{0}' removed from partition '{1}'", accountName, base.PartitionID);
	}

	/// <summary>Gets a value indicating whether there is a working connection to a User Profile Application in the specified service context.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="serviceContext"></param>
	public static bool IsAvailable(SPServiceContext serviceContext)
	{
		return Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(serviceContext);
	}
}
