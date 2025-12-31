using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.DirectoryServices;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Web.UI;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Directory.Adapter;
using Microsoft.Office.Server.EvaluatorModeProvisioning;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.OperationScopes;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a user profile for a person in the user profile database.</summary>
[ClientCallableType(ServerTypeId = "A3B3B313-DF8C-4192-B623-57B8FA3872D9")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfile : ProfileBase
{
	private enum CreationType : byte
	{
		ExistingUser,
		NewUser,
		UndeletedUser
	}

	internal class ChangeForUser
	{
		internal UserProfileChange Change;

		internal long UserID;

		internal ChangeForUser(UserProfileChange change, long userID)
		{
			Change = change;
			UserID = userID;
		}
	}

	internal enum PicturePlaceholderState
	{
		True = 1,
		False = 0
	}

	internal enum PictureExchangeSyncState
	{
		True = 1,
		False = 0
	}

	internal const int c_personalSiteInstantiationStatePermissionsCodePrefix = 4096;

	internal const int c_personalSiteInstantiationStateErrorCodePrefix = 8192;

	private const string c_MySiteStorageDeploymentScenarioFeature = "0EE1129F-A2F3-41A9-9E9C-C7EE619A8C33";

	private const string c_MySiteSocialDeploymentScenarioFeature = "B2741073-A92B-4836-B1D8-D5E9D73679BB";

	private const int PersonalSiteFirstCreationErrorMaximumLength = 500;

	private UserProfileManager m_objManager;

	private Dictionary<string, UserProfileValueCollection> m_UserProfileFields;

	private QuickLinkManager m_objMyLinks;

	private PersonalizationLinkManager m_objMyPersonalizationLinks;

	private ColleagueManager m_objMyColleagues;

	private List<Microsoft.Office.Server.UserProfiles.ColleagueData> m_colleagueRecordIds;

	private MembershipManager m_objMyMemberships;

	private SuggestionManager m_objMySuggestions;

	private FollowedContent m_objFollowedContent;

	private bool m_bReportsInited;

	private UserProfile m_usersManager;

	private UserProfile[] m_usersPeers;

	private UserProfile[] m_usersReports;

	private bool m_bExtendedReportsInited;

	private UserProfile[] m_usersExtendedReports;

	private CreationType creationType;

	private bool m_bDelayedLoading = true;

	private bool m_bManagersInited;

	private UserProfile m_CommonManager;

	private UserProfile[] m_Managers;

	private bool m_bMyOrganizationsInited;

	private OrganizationProfile[] m_myOrganizations;

	private OrganizationProfile[] m_myOrganizationChains;

	private OrganizationProfile[] m_myOrganizationsDirect;

	private bool m_bLoadedFromUserData;

	private bool m_bIsPlaceHolder;

	private bool? m_bIsSelf;

	private string[] m_multiLoginAccounts;

	private UserProfile[] m_CachedManagers;

	private List<long> m_CachedManagerIDs = new List<long>();

	private long? m_CachedCommonManagerID;

	private bool m_bManagersCached;

	private bool m_bCommonManagerCached;

	private bool m_isWindowsAccount;

	private bool m_isWindowsAccountInited;

	private Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager m_mySiteInstantiationManager;

	private string m_MySiteHostLayoutsFolder;

	internal string m_strPersonalSiteUrl;

	private Microsoft.Office.Server.UserProfiles.PrivacyItemLoader m_objPrivacyItemLoader;

	private DateTime m_PictureFileLastModifiedTime = DateTime.MinValue;

	private bool m_bIsPictureFileImportedFromExchange;

	private bool m_pictureFilePropertiesInited;

	private string m_ValidatedPictureUrlWithParameters;

	private UserProfile[] m_CachedDirectReports;

	private List<long> m_CachedDirectReportIDs = new List<long>();

	private bool m_bDirectReportsCached;

	private UserProfile[] m_CachedPeers;

	private List<long> m_CachedPeerIDs = new List<long>();

	private bool m_bPeersCached;

	private bool m_bRemotePersonalSiteHostUrlInited;

	private Uri m_RemotePersonalSiteHostUrl;

	private bool m_bHybridRemotePersonalSiteHostUrlInited;

	private Uri m_HybridRemotePersonalSiteHostUrl;

	private bool? m_isLocalRegionPersonalSite;

	private Guid? m_tenantInstanceId;

	[ClientCallable]
	internal bool IsSelf => IsUserSelf();

	internal bool IsPlaceHolder => m_bIsPlaceHolder;

	public string[] MultiloginAccounts
	{
		get
		{
			if (m_multiLoginAccounts != null)
			{
				return m_multiLoginAccounts;
			}
			using (new SPMonitoredScope("UserProfile.RetrieveMultiloginAccounts", TraceSeverity.Medium))
			{
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_GetMultiloginAccounts");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
				try
				{
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
					List<string> list = new List<string>();
					while (sqlDataReader.Read())
					{
						string safeString = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["NTName"]);
						list.Add(safeString);
					}
					m_multiLoginAccounts = list.ToArray();
					if (m_multiLoginAccounts == null)
					{
						m_multiLoginAccounts = new string[0];
					}
					return m_multiLoginAccounts;
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1869051504u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.MultiloginAccounts Exception (UserId = '{0}'): {1}", m_Guid, ex);
					return null;
				}
			}
		}
	}

	public sealed override ProfileManagerBase ProfileManagerBase => m_objManager;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> object for this user profile.</summary>
	/// <returns>Microsoft.SharePoint.Portal.UserProfiles.UserProfileManager that contains the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> object for this user profile.</returns>
	public UserProfileManager ProfileManager => m_objManager;

	internal sealed override UserProfileManager UserProfileManager => m_objManager;

	internal sealed override Guid PartitionID => UserProfileManager.PartitionID;

	internal bool IsWindowsAccount
	{
		get
		{
			if (m_isWindowsAccountInited)
			{
				return m_isWindowsAccount;
			}
			string accountName = AccountName;
			m_isWindowsAccount = IsWindowsAccountName(accountName);
			m_isWindowsAccountInited = true;
			return m_isWindowsAccount;
		}
	}

	private Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager MySiteInstantiationManager
	{
		get
		{
			if (m_mySiteInstantiationManager == null)
			{
				m_mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(this);
			}
			return m_mySiteInstantiationManager;
		}
	}

	internal bool CanUseMicrobloggingAndFollowing => MySiteInstantiationManager.UserPersonalSiteInstantiationContext.CanUseMicrobloggingAndFollowing;

	internal bool CanCreatePersonalSite => MySiteInstantiationManager.UserPersonalSiteInstantiationContext.CanCreatePersonalSite;

	internal string MySiteHostLayoutsFolder
	{
		get
		{
			if (m_MySiteHostLayoutsFolder == null)
			{
				m_MySiteHostLayoutsFolder = SPUrlUtility.CombineUrl(m_objManager.MySiteHostUrl, Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.PersonalSiteInstantiationContext.GetLayoutsFolder(m_objManager.MySiteHostCompatibilityLevel));
			}
			return m_MySiteHostLayoutsFolder;
		}
	}

	internal bool CanPersonalize => MySiteInstantiationManager.UserPersonalSiteInstantiationContext.CanPersonalize;

	internal bool HasFullAccessRights
	{
		get
		{
			if (!IsUserSelf())
			{
				return m_objManager.IsProfileAdmin;
			}
			return true;
		}
	}

	internal bool IsProfileAdmin => m_objManager.IsProfileAdmin;

	internal byte[] BinaryID
	{
		get
		{
			if (m_bSID == null)
			{
				set_SID();
			}
			return m_bSID;
		}
	}

	[ClientCallable]
	public PersonalSiteCapabilities PersonalSiteCapabilities
	{
		get
		{
			object value = this["SPS-PersonalSiteCapabilities"].Value;
			if (value != null)
			{
				return (PersonalSiteCapabilities)value;
			}
			ULS.SendTraceTag(2200799u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "UserProfile.PersonalSiteCapabilities not yet evaluated.");
			PersonalSiteCapabilities personalSiteCapabilities = PersonalSiteCapabilities.None;
			if (!IsUserSelf())
			{
				return personalSiteCapabilities;
			}
			string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(m_objManager.UserProfileApplicationProxy.GetMySitePortalUrl(SPUrlZone.Default, m_objManager.PartitionID));
			if (string.IsNullOrEmpty(text))
			{
				return personalSiteCapabilities;
			}
			using SPSite sPSite = new SPSite(text);
			SPWebApplication webApplication = sPSite.WebApplication;
			if (webApplication == null)
			{
				ULS.SendTraceTag(2413915u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "UserProfile.PersonalSiteCapabilities Unable to locate webApp.");
				throw new InvalidOperationException();
			}
			SPFarm farm = webApplication.Farm;
			if (farm == null)
			{
				ULS.SendTraceTag(2413916u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "UserProfile.PersonalSiteCapabilities Unable to locate farm.");
				throw new InvalidOperationException();
			}
			IClaimsPrincipal claimsPrincipal = Thread.CurrentPrincipal as IClaimsPrincipal;
			if (claimsPrincipal == null && PersonalSite != null)
			{
				PersonalSite.Close();
				return personalSiteCapabilities;
			}
			if (webApplication.UseClaimsAuthentication && farm.UserLicensingEnabled && webApplication.IsUserLicensedForEntity("PersonalSiteRestriction"))
			{
				personalSiteCapabilities = PersonalSiteCapabilities.Guest;
				string text2 = ((HttpContext.Current != null && HttpContext.Current.User != null && HttpContext.Current.User.Identity != null) ? HttpContext.Current.User.Identity.Name : string.Empty);
				string name = Thread.CurrentPrincipal.Identity.Name;
				string name2 = WindowsIdentity.GetCurrent().Name;
				ULS.SendTraceWithCallStackTag(3981504u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile: AccountName: [{0}], strCurrentAccountName: [{1}], currentUserFromHttp:[{2}], currentUserFromCurrentPrincipal:[{3}], currentUserFromWindowsIdentity:[{4}], site:[{5}]", AccountName, m_objManager.strCurrentAccountName, text2, name, name2, text);
			}
			UpdatePersonalSiteCapabilities(personalSiteCapabilities);
			return personalSiteCapabilities;
		}
	}

	[ClientCallable]
	public PersonalSiteInstantiationState PersonalSiteInstantiationState
	{
		get
		{
			try
			{
				PersonalSiteInstantiationState personalSiteInstantiationState = PersonalSiteInstantiationState.Uninitialized;
				UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteInstantiationState"];
				if (userProfileValueCollection.Count != 0)
				{
					personalSiteInstantiationState = (PersonalSiteInstantiationState)userProfileValueCollection.Value;
				}
				ULS.SendTraceTag(2418635u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Property get of UserProfile.PersonalSiteInstantiationState for user {0}. Returning: {1}", this["AccountName"].Value, personalSiteInstantiationState.ToString());
				return personalSiteInstantiationState;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2418636u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Property get of UserProfile.PersonalSiteInstantiationState for user {0} silently failed with the following exception: {1}", this["AccountName"].Value, ex);
				return PersonalSiteInstantiationState.Uninitialized;
			}
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public DateTime PersonalSiteFirstCreationTime
	{
		get
		{
			try
			{
				UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteFirstCreationTime"];
				if (userProfileValueCollection.Count <= 0 || userProfileValueCollection.Value == null)
				{
					return DateTime.MinValue;
				}
				return (DateTime)userProfileValueCollection.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3981505u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Property get of UserProfile.PersonalSiteFirstCreationTime for user {0} silently failed with the following exception: {1}", this["AccountName"].Value, ex.ToString());
				return DateTime.MinValue;
			}
		}
		internal set
		{
			if (value.Kind == DateTimeKind.Utc)
			{
				SetProfileFieldUnvalidatedValue("SPS-PersonalSiteFirstCreationTime", value, setDirty: true);
				return;
			}
			ULS.SendTraceWithCallStackTag(3981506u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Property get of UserProfile.PersonalSiteFirstCreationTime for user {0} silently failed because the time wasnt UTC.", this["AccountName"].Value);
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public DateTime PersonalSiteLastCreationTime
	{
		get
		{
			try
			{
				UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteLastCreationTime"];
				if (userProfileValueCollection.Count <= 0 || userProfileValueCollection.Value == null)
				{
					return DateTime.MinValue;
				}
				return (DateTime)userProfileValueCollection.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3981507u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Property get of UserProfile.PersonalSiteLastCreationTime for user {0} silently failed with the following exception: {1}", this["AccountName"].Value, ex.ToString());
				return DateTime.MinValue;
			}
		}
		internal set
		{
			if (value.Kind == DateTimeKind.Utc)
			{
				SetProfileFieldUnvalidatedValue("SPS-PersonalSiteLastCreationTime", value, setDirty: true);
				return;
			}
			ULS.SendTraceWithCallStackTag(3981508u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Property get of UserProfile.PersonalSiteLastCreationTime for user {0} silently failed because the time wasnt UTC.", this["AccountName"].Value);
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public int PersonalSiteNumberOfRetries
	{
		get
		{
			try
			{
				UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteNumberOfRetries"];
				if (userProfileValueCollection.Count <= 0 || userProfileValueCollection.Value == null)
				{
					return 0;
				}
				return (int)userProfileValueCollection.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3981509u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Property get of UserProfile.PersonalSiteNumberOfRetries for user {0} silently failed with the following exception: {1}", this["AccountName"].Value, ex.ToString());
				return 0;
			}
		}
		internal set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			SetProfileFieldUnvalidatedValue("SPS-PersonalSiteNumberOfRetries", value, setDirty: true);
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public string PersonalSiteFirstCreationError
	{
		get
		{
			try
			{
				UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteFirstCreationError"];
				if (userProfileValueCollection.Count <= 0 || userProfileValueCollection.Value == null)
				{
					return string.Empty;
				}
				return (string)userProfileValueCollection.Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3981510u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Property get of UserProfile.PersonalSiteLastCreationError for user {0} silently failed with the following exception: {1}", this["AccountName"].Value, ex.ToString());
				return string.Empty;
			}
		}
		internal set
		{
			string text = (string.IsNullOrWhiteSpace(value) ? string.Empty : value.Trim());
			if (text.Length > 500)
			{
				text = text.Substring(0, 500);
			}
			SetProfileFieldUnvalidatedValue("SPS-PersonalSiteFirstCreationError", value, setDirty: true);
		}
	}

	/// <summary>Gets the personal site of the user.</summary>
	/// <returns> The personal site of the user.</returns>
	[ClientCallable]
	public SPSite PersonalSite => GetPersonalSite(Microsoft.Office.Server.UserProfiles.GetPersonalSiteOptions.None);

	[ClientCallable]
	public string UrlToCreatePersonalSite
	{
		get
		{
			string text = MakePersonalSiteUrl();
			if (string.IsNullOrEmpty(text))
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = m_objManager.UserProfileApplicationProxy;
				if (userProfileApplicationProxy != null)
				{
					string strUrl = MakeAbsolutePersonalSiteHostUrl(ServerApplication.CurrentUrlZone);
					text = AppendMySiteToUrl(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(strUrl));
				}
				else
				{
					text = AppendMySiteToUrl("/");
				}
			}
			return text;
		}
	}

	[ClientCallable]
	public string FollowPersonalSiteUrl
	{
		get
		{
			if (FollowedContent.IsHybridFollowFlightOn())
			{
				Uri uri = (IsFollowingHybridSetting() ? HybridRemotePersonalSiteHostUrl : null);
				string text = ((uri == null) ? null : uri.ToString());
				if (!string.IsNullOrWhiteSpace(text))
				{
					return AppendMySiteToUrl(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text.Trim()));
				}
			}
			return UrlToCreatePersonalSite;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.PrivacyItemLoader PrivacyItemLoader
	{
		get
		{
			if (m_objPrivacyItemLoader == null)
			{
				m_objPrivacyItemLoader = new Microsoft.Office.Server.UserProfiles.PrivacyItemLoader(this);
			}
			return m_objPrivacyItemLoader;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLinkManager" /> object for this user profile.</summary>
	/// <returns>Microsoft.SharePoint.Portal.UserProfiles.QuickLinkManager that contains <see cref="T:Microsoft.Office.Server.UserProfiles.QuickLinkManager" /> object for this user profile.</returns>
	public QuickLinkManager QuickLinks
	{
		get
		{
			if (m_objMyLinks == null)
			{
				m_objMyLinks = new QuickLinkManager(this);
			}
			return m_objMyLinks;
		}
	}

	/// <summary>Gets a PersonalizationLinkManager object that enables you to access and modify this user's personalization links.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalizationLinkManager" />
	/// </returns>
	public PersonalizationLinkManager PersonalizationLinks
	{
		get
		{
			if (m_objMyPersonalizationLinks == null)
			{
				m_objMyPersonalizationLinks = new PersonalizationLinkManager(this);
			}
			return m_objMyPersonalizationLinks;
		}
	}

	/// <summary>Gets a ColleagueManager object that enables you to access and modify this user's colleagues.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.ColleagueManager" />
	/// </returns>
	public ColleagueManager Colleagues
	{
		get
		{
			if (m_objMyColleagues == null)
			{
				m_objMyColleagues = new ColleagueManager(this);
			}
			return m_objMyColleagues;
		}
	}

	/// <summary>Gets a MembershipManager object that enables you to access and modify this user's group memberships.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipManager" />
	/// </returns>
	public MembershipManager Memberships
	{
		get
		{
			if (m_objMyMemberships == null)
			{
				m_objMyMemberships = new MembershipManager(this);
			}
			return m_objMyMemberships;
		}
	}

	/// <summary>Returns a SuggestionManager object that enables you to create and retrieve this user’s colleague and keyword suggestions.</summary>
	public SuggestionManager Suggestions
	{
		get
		{
			if (m_objMySuggestions == null)
			{
				m_objMySuggestions = new SuggestionManager(this, bypassSecurity: false);
			}
			return m_objMySuggestions;
		}
	}

	[ClientCallable]
	public FollowedContent FollowedContent
	{
		get
		{
			if (m_objFollowedContent == null)
			{
				m_objFollowedContent = new FollowedContent(this);
			}
			return m_objFollowedContent;
		}
	}

	internal DateTime PictureFileLastModifiedTime
	{
		get
		{
			InitPictureFileProperties();
			return m_PictureFileLastModifiedTime;
		}
	}

	internal string ValidatedPictureUrlWithParameters
	{
		get
		{
			if (m_ValidatedPictureUrlWithParameters == null)
			{
				string text = string.Empty;
				ProfileValueCollectionBase profileValueCollectionBase = this["PictureURL"];
				if (profileValueCollectionBase != null && profileValueCollectionBase.Value != null)
				{
					text = profileValueCollectionBase.Value as string;
				}
				try
				{
					m_ValidatedPictureUrlWithParameters = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetValidatedPictureUrlWithParameters(text, PictureTimestamp, HasPlaceholderPicture ? 1 : 0);
				}
				catch (Exception)
				{
					m_ValidatedPictureUrlWithParameters = text;
				}
			}
			return m_ValidatedPictureUrlWithParameters;
		}
	}

	internal string PictureTimestamp
	{
		get
		{
			string result = string.Empty;
			try
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PictureTimestamp"];
				if (profileValueCollectionBase != null && profileValueCollectionBase.Value != null)
				{
					result = profileValueCollectionBase.Value as string;
				}
			}
			catch (Exception)
			{
			}
			return result;
		}
		set
		{
			try
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PictureTimestamp"];
				if (profileValueCollectionBase != null)
				{
					SetProfileFieldUnvalidatedValue("SPS-PictureTimestamp", value, setDirty: true);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	internal bool HasPlaceholderPicture
	{
		get
		{
			bool result = false;
			try
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PicturePlaceholderState"];
				if (profileValueCollectionBase != null)
				{
					result = profileValueCollectionBase.Value != null && (int)profileValueCollectionBase.Value == 1;
				}
			}
			catch (Exception)
			{
			}
			return result;
		}
		set
		{
			try
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PicturePlaceholderState"];
				if (profileValueCollectionBase != null)
				{
					SetProfileFieldUnvalidatedValue("SPS-PicturePlaceholderState", value ? 1 : 0, setDirty: true);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	[ClientCallable]
	public bool PictureImportEnabled
	{
		get
		{
			bool result = false;
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
			{
				try
				{
					ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PictureExchangeSyncState"];
					if (profileValueCollectionBase != null)
					{
						result = profileValueCollectionBase.Value != null && (int)profileValueCollectionBase.Value == 1;
					}
				}
				catch (Exception)
				{
				}
				return result;
			}
			InitPictureFileProperties();
			return m_bIsPictureFileImportedFromExchange;
		}
		set
		{
			try
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["SPS-PictureExchangeSyncState"];
				if (profileValueCollectionBase != null)
				{
					SetProfileFieldUnvalidatedValue("SPS-PictureExchangeSyncState", value ? 1 : 0, setDirty: true);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	internal List<Microsoft.Office.Server.UserProfiles.ColleagueData> ColleagueData => m_colleagueRecordIds;

	/// <summary>Gets or sets the value the represents the display name of this user profile.</summary>
	[ClientCallable]
	public override string DisplayName
	{
		get
		{
			return (string)this["PreferredName"].Value;
		}
		set
		{
			GetProfileField("PreferredName").Value = value;
		}
	}

	public sealed override ProfileType ProfileType => ProfileType.User;

	public override ProfileBase Parent
	{
		get
		{
			return GetManager();
		}
		set
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs37"));
		}
	}

	internal static int AllViewerRights => 31;

	/// <summary>Contains a specified property value.</summary>
	/// <returns>Object that contains the specified property value. The <see cref="P:Microsoft.Office.Server.UserProfiles.UserProfile.Item(System.String)" /> property returns the value in the data type specified in the profile property schema <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyCollection" />. When setting a property value, it is expected to be either the correct data type or a string that can be parsed to the correct data type. When passing a string, all properties must be formatted using the portal site's culture settings except for dates, which must be formatted using the invariant culture.</returns>
	/// <param name="strPropName">The property name.</param>
	public UserProfileValueCollection this[string strPropName]
	{
		get
		{
			if (m_UserProfileFields.TryGetValue(strPropName, out var value))
			{
				return value;
			}
			ProfileSubtypeProperty propertyByName = base.Properties.GetPropertyByName(strPropName);
			if (propertyByName == null)
			{
				throw new PropertyNotDefinedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs33"), new object[1] { strPropName }));
			}
			if (m_bDelayedLoading)
			{
				ULS.SendTraceTag(7639495u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PartitionId: {0}. Loaded from user data = {1}. Delay loading additional properties, triggered by property {2}", m_objManager.PartitionID, m_bLoadedFromUserData, strPropName);
				using (new SPMonitoredScope("UserProfile.RetrieveUserDelayLoad", TraceSeverity.Medium))
				{
					RetrieveUser(AccountName, m_Guid, null, null, loadFullProfile: true);
				}
			}
			return GetProfileField(propertyByName.Name);
		}
	}

	/// <summary>Gets the personal URL of the user.</summary>
	/// <returns>String that shows the personal URL of the user.</returns>
	public Uri PersonalUrl
	{
		get
		{
			string text = MakePersonalSiteUrl();
			if (text != null)
			{
				return new Uri(text);
			}
			return PublicUrl;
		}
	}

	/// <summary>Gets the absolute URL string to the user's remote personal site host, if any exists.</summary>
	public Uri RemotePersonalSiteHostUrl
	{
		get
		{
			if (m_bRemotePersonalSiteHostUrlInited)
			{
				return m_RemotePersonalSiteHostUrl;
			}
			GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.Get(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID);
			string text = globalPersonalSitesListSyncedListLoader.GetGlobalPersonalSiteUrlForUser(this);
			if (string.IsNullOrEmpty(text) && !IsLocalRegionPersonalSite)
			{
				IList<Microsoft.Office.Server.UserProfiles.TenantInstanceInfo> source = Microsoft.Office.Server.UserProfiles.TenantInstanceInfo.LoadTenantInstanceInfos(ProfileManager.PartitionID);
				Microsoft.Office.Server.UserProfiles.TenantInstanceInfo tenantInstanceInfo = source.FirstOrDefault((Microsoft.Office.Server.UserProfiles.TenantInstanceInfo x) => x.InstanceId == TenantInstanceId);
				if (tenantInstanceInfo == null)
				{
					ULS.SendTraceTag(8439377u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Could not find MySite Host Url from tenant ServiceInfo. User [{0}] provisioned instance is {1}", AccountName, TenantInstanceId);
					throw new Microsoft.Office.Server.UserProfiles.RemotePersonalSiteHostException(StringResourceManager.GetString("Exception_MySite_RegionalMySiteHostNotFound"));
				}
				text = tenantInstanceInfo.MySiteHostUrl;
			}
			if (string.IsNullOrEmpty(text))
			{
				m_bRemotePersonalSiteHostUrlInited = true;
				return null;
			}
			Uri uri = new Uri(UrlUtility.EnsureNoTrailingSlash(text));
			Uri uri2 = new Uri(UrlUtility.EnsureNoTrailingSlash(UserProfileManager.MySiteHostUrl));
			if (UrlUtility.EquivalentUris(uri, uri2))
			{
				m_bRemotePersonalSiteHostUrlInited = true;
				return null;
			}
			SPSite sPSite = null;
			if (HttpContext.Current != null)
			{
				sPSite = SPControl.GetContextSite(HttpContext.Current);
			}
			m_RemotePersonalSiteHostUrl = new Uri(SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(text, sPSite?.Zone ?? SPUrlZone.Default));
			m_bRemotePersonalSiteHostUrlInited = true;
			return m_RemotePersonalSiteHostUrl;
		}
	}

	internal bool IsPersonalSiteRemote
	{
		get
		{
			if (IsLocalRegionPersonalSite)
			{
				return RemotePersonalSiteHostUrl != null;
			}
			return true;
		}
	}

	public Uri HybridRemotePersonalSiteHostUrl
	{
		get
		{
			if (ServerApplication.IsSPO)
			{
				m_HybridRemotePersonalSiteHostUrl = null;
				return m_HybridRemotePersonalSiteHostUrl;
			}
			if (m_bHybridRemotePersonalSiteHostUrlInited)
			{
				return m_HybridRemotePersonalSiteHostUrl;
			}
			try
			{
				Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader globalHybridPersonalSiteSyncedListLoader = Microsoft.Office.Server.UserProfiles.GlobalHybridPersonalSiteSyncedListLoader.Get(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID);
				string globalHybridPersonalSiteUrlForUser = globalHybridPersonalSiteSyncedListLoader.GetGlobalHybridPersonalSiteUrlForUser(this);
				m_bHybridRemotePersonalSiteHostUrlInited = true;
				if (string.IsNullOrEmpty(globalHybridPersonalSiteUrlForUser))
				{
					m_HybridRemotePersonalSiteHostUrl = null;
				}
				else
				{
					m_HybridRemotePersonalSiteHostUrl = new Uri(globalHybridPersonalSiteUrlForUser);
				}
			}
			catch (Exception ex)
			{
				Tracer.TraceLogError("UserProfile.HybridRemotePersonalSiteHostUrl Exception {0}", ex);
				m_HybridRemotePersonalSiteHostUrl = null;
			}
			return m_HybridRemotePersonalSiteHostUrl;
		}
	}

	internal bool IsPersonalSiteHybridRemote => HybridRemotePersonalSiteHostUrl != null;

	internal bool IsLocalRegionPersonalSite
	{
		get
		{
			if (!m_isLocalRegionPersonalSite.HasValue)
			{
				if (UserProfileManager.PersonalSiteRegionalPlacement)
				{
					Guid tenantInstanceId = UserProfileManager.SiteSubscription.GetTenantInstanceId();
					m_isLocalRegionPersonalSite = tenantInstanceId != Guid.Empty && tenantInstanceId == TenantInstanceId;
					ULS.SendTraceTag(8439378u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "IsLocalRegionPersonalSite={0}. User [{1}] provisioned instance is {2}, current tenant instance is {3}", m_isLocalRegionPersonalSite.Value, AccountName, TenantInstanceId, tenantInstanceId);
				}
				else
				{
					m_isLocalRegionPersonalSite = true;
				}
			}
			return m_isLocalRegionPersonalSite.Value;
		}
	}

	internal Guid TenantInstanceId
	{
		get
		{
			if (!m_tenantInstanceId.HasValue)
			{
				object value = this["SPS-TenantInstanceId"].Value;
				m_tenantInstanceId = ((value != null) ? ((Guid)value) : Guid.Empty);
			}
			return m_tenantInstanceId.Value;
		}
	}

	[ClientCallable]
	public override Uri PublicUrl
	{
		get
		{
			string userProfileURL = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetUserProfileURL(m_objManager.MySiteHostUrl, "?accountname=", m_UserProfileFields["AccountName"].ToString());
			if (!string.IsNullOrEmpty(userProfileURL))
			{
				return new Uri(userProfileURL);
			}
			return null;
		}
	}

	[ClientCallable]
	internal string MySiteHostUrl => m_objManager.MySiteHostUrl;

	[ClientCallable]
	public string AccountName => (string)GetProfileField("AccountName").Value;

	[ClientCallable]
	public string SipAddress => (string)GetProfileField("SPS-SipAddress").Value;

	[ClientCallable]
	public string JobTitle => (string)GetProfileField("Title").Value;

	[ClientCallable]
	public string PictureUrl => (string)GetProfileField("PictureURL").Value;

	[ClientCallable]
	internal bool IsPrivacySettingOn => FeedPrivacyActivity == Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.All;

	internal Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions FeedPrivacyActivity
	{
		get
		{
			object value = this["SPS-PrivacyActivity"].Value;
			if (value != null)
			{
				return (Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions)value;
			}
			ULS.SendTraceTag(1857439u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "UserProfile.FeedPrivacyActivity is null");
			return Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.None;
		}
	}

	[ClientCallable]
	internal bool IsPeopleListPublic
	{
		get
		{
			object value = this["SPS-PrivacyPeople"].Value;
			if (value != null)
			{
				return (bool)value;
			}
			return false;
		}
	}

	public string FeedIdentifier => (string)this["SPS-FeedIdentifier"].Value;

	[ClientCallable]
	public int O15FirstRunExperience
	{
		get
		{
			object value = this["SPS-O15FirstRunExperience"].Value;
			if (value != null)
			{
				return Convert.ToInt32(value, NumberFormatInfo.InvariantInfo) & 0xFFFF;
			}
			return 0;
		}
		internal set
		{
			value = checked((int)((uint)(value & 0xFFFF) | (uint)(MySiteFirstRunExperience << 16)));
			this["SPS-O15FirstRunExperience"].SetUnvalidatedValue(value);
		}
	}

	[ClientCallable]
	public int MySiteFirstRunExperience
	{
		get
		{
			object value = this["SPS-O15FirstRunExperience"].Value;
			if (value != null)
			{
				return Convert.ToInt32(value, NumberFormatInfo.InvariantInfo) >> 16;
			}
			return 0;
		}
		set
		{
			value = (value << 16) | (O15FirstRunExperience & 0xFFFF);
			this["SPS-O15FirstRunExperience"].SetUnvalidatedValue(value);
		}
	}

	public int EmailOptin
	{
		get
		{
			object value = this["SPS-EmailOptin"].Value;
			if (value != null)
			{
				return Convert.ToInt32(value, NumberFormatInfo.InvariantInfo);
			}
			return 0;
		}
	}

	public string StatusNote => (string)this["SPS-StatusNotes"].Value;

	internal static bool IsInstantiationStatePermissions(PersonalSiteInstantiationState instantiationState)
	{
		if (instantiationState >= PersonalSiteInstantiationState.PermissionsGeneralFailure)
		{
			return instantiationState < PersonalSiteInstantiationState.ErrorGeneralFailure;
		}
		return false;
	}

	internal static bool IsInstantiationStateError(PersonalSiteInstantiationState instantiationState)
	{
		return instantiationState >= PersonalSiteInstantiationState.ErrorGeneralFailure;
	}

	internal static UserProfile GetOrCreateUserProfile(UserProfileManager profileManager, string accountName, string preferredName, bool forceIsSelf)
	{
		return GetOrCreateUserProfile(profileManager, null, accountName, preferredName, forceIsSelf);
	}

	internal static UserProfile GetOrCreateUserProfile(UserProfileManager profileManager, byte[] sid, string accountName, string preferredName, bool forceIsSelf)
	{
		CheckParameter(accountName, "accountName", 400);
		UserProfile userProfile = new UserProfile(profileManager);
		if (forceIsSelf)
		{
			userProfile.m_bIsSelf = true;
		}
		else if (string.Equals(accountName, profileManager.strCurrentAccountName, StringComparison.OrdinalIgnoreCase))
		{
			userProfile.m_bIsSelf = true;
		}
		userProfile.AutoFillPropertiesFromAD(accountName);
		UserProfileValueCollection profileField = userProfile.GetProfileField("PreferredName");
		if (!string.IsNullOrEmpty(preferredName))
		{
			profileField.SetUnvalidatedValue(preferredName, setDirty: true);
		}
		userProfile.GetProfileField("AccountName").SetUnvalidatedValue(accountName, setDirty: false);
		if (sid == null || sid.Length == 0)
		{
			userProfile.set_SID();
		}
		else
		{
			userProfile.set_SID(sid);
		}
		userProfile.GetProfileField("SID").IsDirty = true;
		userProfile.GetOrCreateProfile();
		if (userProfile.creationType == CreationType.NewUser)
		{
			userProfile.SetProfileFieldUnvalidatedValue("UserName", GetUserName(accountName), setDirty: true);
		}
		bool allowUnsafeUpdates = userProfile.IsUserSelf();
		userProfile.Commit(allowUnsafeUpdates);
		return userProfile;
	}

	internal UserProfile(UserProfileManager objManager, SqlDataReader reader, bool shouldCloseReader = true, long[] initPropertyIDs = null)
	{
		m_ViewerRights = 1;
		m_objManager = objManager;
		Initialize();
		Load(reader, bFirstRead: false, firstReaderIsViewerRights: false, includeColleagueRecords: false, includeLanguageAndRegionalSettings: true, shouldCloseReader);
		if (initPropertyIDs != null)
		{
			initializeNoValueProperties(initPropertyIDs);
		}
	}

	internal UserProfile(UserProfileManager objManager, string strAcct)
		: this(objManager, strAcct, doNotResolveToMasterAccount: false, forceUserIsSelf: false, loadFullProfile: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, string strAcct, bool loadFullProfile)
		: this(objManager, strAcct, doNotResolveToMasterAccount: false, forceUserIsSelf: false, loadFullProfile)
	{
	}

	internal UserProfile(UserProfileManager objManager, string strAcct, bool doNotResolveToMasterAccount, bool forceUserIsSelf)
		: this(objManager, strAcct, doNotResolveToMasterAccount, forceUserIsSelf, loadFullProfile: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, string strAcct, bool doNotResolveToMasterAccount, bool forceUserIsSelf, bool loadFullProfile, bool loadColleagueRecordIds = false, string strEmail = null, bool bPlaceHolder = false)
	{
		if (string.IsNullOrEmpty(strAcct) && string.IsNullOrEmpty(strEmail))
		{
			throw new ArgumentException(StringResourceManager.GetString("UserProfile_AccountEmptyOrNull_Error_Text"), "strAcct");
		}
		m_objManager = objManager;
		Initialize();
		if (forceUserIsSelf)
		{
			m_bIsSelf = true;
		}
		m_bIsPlaceHolder = bPlaceHolder;
		if (bPlaceHolder)
		{
			CreatePlaceHolder(strAcct);
		}
		else
		{
			RetrieveUser(strAcct, Guid.Empty, null, null, doNotResolveToMasterAccount, loadFullProfile, loadColleagueRecordIds, strEmail);
		}
	}

	internal UserProfile(UserProfileManager objManager, Guid guid)
		: this(objManager, guid, loadFullProfile: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, Guid guid, bool loadFullProfile)
		: this(objManager, guid, loadFullProfile, loadColleagueRecordIds: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, Guid guid, bool loadFullProfile, bool loadColleagueRecordIds)
	{
		if (guid == Guid.Empty)
		{
			throw new ArgumentException(StringResourceManager.GetString("UserProfile_AccountGuidEmptyOrNull_Error_Text"), "guid");
		}
		m_objManager = objManager;
		Initialize();
		set_ID(guid);
		RetrieveUser(null, guid, null, null, doNotResolveToMasterAccount: false, loadFullProfile, loadColleagueRecordIds);
	}

	internal UserProfile(UserProfileManager objManager, long recordId)
	{
		if (recordId < 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("UserProfile_AccountRecordIdEmptyOrNull_Error_Text"), "recordId");
		}
		m_objManager = objManager;
		Initialize();
		RetrieveUser(null, Guid.Empty, null, recordId);
	}

	internal UserProfile(UserProfileManager objManager, long recordId, bool doNotResolveToMasterAccount)
		: this(objManager, recordId, doNotResolveToMasterAccount, loadFullProfile: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, long recordId, bool doNotResolveToMasterAccount, bool loadFullProfile)
	{
		if (recordId < 0)
		{
			throw new ArgumentException(StringResourceManager.GetString("UserProfile_AccountRecordIdEmptyOrNull_Error_Text"), "recordId");
		}
		m_objManager = objManager;
		Initialize();
		RetrieveUser(recordId, doNotResolveToMasterAccount, loadFullProfile);
	}

	internal UserProfile(UserProfileManager objManager, byte[] bSid)
		: this(objManager, bSid, loadFullProfile: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, byte[] bSid, bool loadFullProfile)
		: this(objManager, bSid, loadFullProfile, loadColleagueRecordIds: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, byte[] bSid, bool loadFullProfile, bool loadColleagueRecordIds)
		: this(objManager, bSid, loadFullProfile, loadColleagueRecordIds, forceIsSelf: false)
	{
	}

	internal UserProfile(UserProfileManager objManager, byte[] bSid, bool loadFullProfile, bool loadColleagueRecordIds, bool forceIsSelf)
	{
		if (bSid == null)
		{
			throw new ArgumentNullException("bSid", "bsid cannot be null");
		}
		m_objManager = objManager;
		if (forceIsSelf)
		{
			m_bIsSelf = true;
		}
		Initialize();
		set_SID(bSid);
		RetrieveUser(null, Guid.Empty, bSid, null, doNotResolveToMasterAccount: false, loadFullProfile, loadColleagueRecordIds);
	}

	internal UserProfile(UserProfileManager objManager, string accountName, string preferredName, string email, string sipAddress, Guid guid, long recordId, int profileSubtypeId, string strPictureUrl, OrganizationProfile[] orgProfiles)
	{
		CheckParameter(accountName, "accountName", 400);
		m_objManager = objManager;
		m_RecordId = recordId;
		m_bDelayedLoading = true;
		base.ProfileSubtypeId = profileSubtypeId;
		Initialize();
		set_ID(guid);
		SetProfileFieldUnvalidatedValue("AccountName", accountName, setDirty: false);
		if (!string.IsNullOrEmpty(preferredName))
		{
			SetProfileFieldUnvalidatedValue("PreferredName", preferredName, setDirty: false);
		}
		else
		{
			SetProfileFieldUnvalidatedValue("PreferredName", GetUserName(accountName), setDirty: false);
		}
		SetProfileFieldUnvalidatedValue("WorkEmail", email, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-SipAddress", sipAddress, setDirty: false);
		SetProfileFieldUnvalidatedValue("PictureURL", strPictureUrl, setDirty: false);
		m_myOrganizations = orgProfiles;
	}

	internal UserProfile(UserProfileManager objManager, string strAccountName, string strPreferredName, string email, string sipAddress, Guid guid, long recordId, int profileSubtypeId, string strPictureUrl, string title, OrganizationProfile[] orgProfiles)
		: this(objManager, strAccountName, strPreferredName, email, sipAddress, guid, recordId, profileSubtypeId, strPictureUrl, orgProfiles)
	{
		SetProfileFieldUnvalidatedValue("Title", title, setDirty: false);
	}

	internal UserProfile(UserProfileManager objManager, string strAccountName, string strPreferredName, string email, string sipAddress, Guid guid, long recordId, int profileSubtypeId, string strTitle, string strDepartment, string strAboutMe, string strPictureURL)
		: this(objManager, strAccountName, strPreferredName, email, sipAddress, guid, recordId, profileSubtypeId, strPictureURL, strTitle, null)
	{
		SetProfileFieldUnvalidatedValue("Department", strDepartment, setDirty: false);
		SetProfileFieldUnvalidatedValue("AboutMe", strAboutMe, setDirty: false);
	}

	private UserProfile(UserProfileManager objManager)
	{
		m_objManager = objManager;
		Initialize();
	}

	internal static UserProfile GetOrCreateUserProfileForImport(UserProfileManager objManager, string accountName, Hashtable properties, bool allowCreation)
	{
		bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, objManager.PartitionID);
		UserProfile userProfile;
		if (allowCreation)
		{
			userProfile = new UserProfile(objManager);
			userProfile.SetProfileFieldUnvalidatedValue("AccountName", accountName, setDirty: false);
			if (properties["ADGuid"] is IList<object> { Count: >0 } list)
			{
				userProfile.SetProfileFieldUnvalidatedValue("ADGuid", list[0], setDirty: true);
			}
			if (!flag)
			{
				if (!SPClaimProviderManager.IsEncodedClaim(accountName) && properties.ContainsKey("SID") && properties["SID"] is IList<object> { Count: >0 } list2)
				{
					userProfile.set_SID((byte[])list2[0]);
				}
			}
			else if (SPClaimProviderManager.IsEncodedClaim(accountName))
			{
				using (new UserOperationContextScope(UserOperationContext.Create(ignoreCache: true)))
				{
					userProfile.set_SID();
				}
			}
			else if (properties["SID"] is IList<object> { Count: >0 } list3)
			{
				userProfile.set_SID((byte[])list3[0]);
			}
			if (userProfile.m_bSID == null)
			{
				userProfile.set_SID();
			}
			userProfile.GetProfileField("SID").IsDirty = true;
			userProfile.GetOrCreateProfile();
		}
		else
		{
			bool flag2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileRestoreEduSupport, objManager.PartitionID);
			byte[] sidFromAccount;
			using ((flag2 && flag) ? new UserOperationContextScope(UserOperationContext.Create(ignoreCache: true)) : null)
			{
				sidFromAccount = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(objManager.UserProfileApplicationProxy, objManager.PartitionID, accountName, IsWindowsAccountName(accountName));
			}
			userProfile = objManager.GetUserProfile(sidFromAccount, loadFullProfile: true);
			if (flag2)
			{
				userProfile.m_RecordId = 0L;
				userProfile.m_Guid = Guid.Empty;
				userProfile.ProfileSubtypeId = 0;
				userProfile.GetOrCreateProfile();
			}
		}
		return userProfile;
	}

	internal UserProfile(UserProfileManager objManager, Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		m_objManager = objManager;
		Initialize();
		Load(userData);
	}

	private void UpdateProfileImportStagingPersonProperty(long importExportId, ProfileTypeProperty property, object[] propertyValues)
	{
		if (m_RecordId == 0)
		{
			Commit();
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = m_objManager.UserProfileApplicationProxy;
		object obj = ((propertyValues != null && propertyValues[0] != null) ? propertyValues[0] : DBNull.Value);
		ULS.SendTraceTag(2478179u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.UpdateProfileImportStagingPersonProperty(): ready to write to staging: PartitionID '{0}', RecordId '{1}', ProfileType '{2}', Property '{3}', Value '{4}'", PartitionID.ToString(), m_RecordId.ToString(CultureInfo.InvariantCulture), ProfileType.ToString(), property.Name, obj.ToString());
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateStagingPersonProperty");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
		sqlCommand.Parameters.Add("@ProfileType", SqlDbType.NVarChar, 20).Value = ProfileType.ToString();
		sqlCommand.Parameters.Add("@PropertyURI", SqlDbType.NVarChar, 250).Value = property.URI;
		sqlCommand.Parameters.Add("@PropertyDN", SqlDbType.NVarChar, 2048).Value = obj;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963010868u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.High, "UserProfileManager.UpdateProfileImportStagingPersonProperty() Property: {0}, Exception: {1}", property.Name, ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs22"));
		}
	}

	private UserProfileValueCollection GetProfileField(string propName)
	{
		if (!m_UserProfileFields.TryGetValue(propName, out var value))
		{
			value = new UserProfileValueCollection(this, m_objManager, propName, null, m_bIsPlaceHolder);
			m_UserProfileFields.Add(propName, value);
		}
		return value;
	}

	private void SetProfileFieldUnvalidatedValue(string propName, object value, bool setDirty)
	{
		if (value != null && !m_bIsPlaceHolder)
		{
			ProfileSubtypeProperty propertyByName = base.Properties.GetPropertyByName(propName);
			if ((propertyByName == null || propertyByName.UserOverridePrivacy || propertyByName.DefaultPrivacy != Privacy.Public) && (!(value is string value2) || !string.IsNullOrEmpty(value2)))
			{
				return;
			}
		}
		if (setDirty && propName == "AccountName")
		{
			throw new PropertyNotEditableException(StringResourceManager.GetString("Exception_UserProfile_cs5"));
		}
		UserProfileValueCollection profileField = GetProfileField(propName);
		if (value != null)
		{
			profileField.SetUnvalidatedValue(value, setDirty);
		}
	}

	protected internal override int GetViewerRights()
	{
		int num = 1073741824;
		if (m_objManager.IgnoreUserPrivacy)
		{
			return AllViewerRights;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetViewerRights");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
		sqlCommand.Parameters.Add("@ViewerNTName", SqlDbType.NVarChar, 400).Value = m_objManager.strCurrentAccountName;
		string value = (string)this["Manager"].Value;
		if (!string.IsNullOrEmpty(value))
		{
			sqlCommand.Parameters.Add("@ManagerNTName", SqlDbType.NVarChar, 400).Value = value;
		}
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			return (int)sqlParameter.Value;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869050485u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetViewerRights() Exception (UserId = '{0}'): {1}", m_Guid, ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs7"));
		}
	}

	private void AutoFillPropertiesFromAD(string strAccountName)
	{
		try
		{
			if (SPClaimProviderManager.IsEncodedClaim(strAccountName) && UserProfileManager.UserProfileApplicationProxy.NoILMUsed && ServerApplication.IsSPO)
			{
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping.GetDCFromPartitionID(UserProfileManager.UserProfileApplicationProxy, UserProfileManager.PartitionID, considerOnlyEdu: true, out var dcId, out var dcName, out var rootDN);
				if (!string.IsNullOrEmpty(dcName))
				{
					SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(strAccountName);
					Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping.ForceImportItemsWithUPN(UserProfileManager.UserProfileApplicationProxy, dcId, dcName, rootDN, new string[1] { sPClaim.Value });
				}
				return;
			}
			UserFormat unt = UserFormat.NTAccountName;
			ResultPropertyCollection userPropCollectionByAccountName = Microsoft.Office.Server.UserProfiles.DS.GetUserPropCollectionByAccountName(strAccountName, unt);
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("SPS-DistinguishedName", "distinguishedName");
			dictionary.Add("SID", "objectSid");
			dictionary.Add("Manager", "manager");
			dictionary.Add("FirstName", "givenName");
			dictionary.Add("LastName", "sn");
			dictionary.Add("WorkPhone", "telephoneNumber");
			dictionary.Add("Office", "physicalDeliveryOfficeName");
			dictionary.Add("Title", "title");
			dictionary.Add("SPS-JobTitle", "title");
			dictionary.Add("PreferredName", "displayName");
			dictionary.Add("Department", "department");
			dictionary.Add("SPS-Department", "department");
			dictionary.Add("PublicSiteRedirect", "wWWHomePage");
			dictionary.Add("SPS-PhoneticDisplayName", "msDS-PhoneticDisplayName");
			dictionary.Add("SPS-PhoneticFirstName", "msDS-PhoneticFirstName");
			dictionary.Add("SPS-PhoneticLastName", "msDS-PhoneticLastName");
			dictionary.Add("SPS-SourceObjectDN", "msDS-SourceObjectDN");
			foreach (ProfileSubtypeProperty property in base.Properties)
			{
				if (!property.IsSection)
				{
					PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[property.CoreProperty.Type];
					AutoFillOneProperty(property, userPropCollectionByAccountName, dictionary, propertyDataType.IsPerson ? UserFormat.DistinguishedName : UserFormat.UNKNOWN);
				}
			}
			string[] propValues = Microsoft.Office.Server.UserProfiles.DS.GetPropValues(userPropCollectionByAccountName, "userPrincipalName");
			string[] propValues2 = Microsoft.Office.Server.UserProfiles.DS.GetPropValues(userPropCollectionByAccountName, "msOnline-UserPrincipalName");
			string text = string.Empty;
			string text2 = string.Empty;
			if (propValues != null && propValues.Length > 0)
			{
				text = propValues[0];
			}
			if (propValues2 != null && propValues2.Length > 0)
			{
				text2 = propValues2[0];
			}
			if (!string.IsNullOrEmpty(text2))
			{
				GetProfileField("SPS-UserPrincipalName").SetUnvalidatedValue(text2);
			}
			else if (!string.IsNullOrEmpty(text))
			{
				GetProfileField("SPS-UserPrincipalName").SetUnvalidatedValue(text);
			}
			string[] propValues3 = Microsoft.Office.Server.UserProfiles.DS.GetPropValues(userPropCollectionByAccountName, "proxyaddresses");
			string text3 = string.Empty;
			string text4 = string.Empty;
			string text5 = string.Empty;
			if (propValues3 != null && propValues3.Length > 0)
			{
				string[] array = propValues3;
				foreach (string text6 in array)
				{
					if (string.IsNullOrEmpty(text3) && text6.StartsWith("sip:", StringComparison.OrdinalIgnoreCase))
					{
						text3 = text6.Substring(4);
					}
					if (string.IsNullOrEmpty(text4) && text6.StartsWith("smtp:", StringComparison.OrdinalIgnoreCase))
					{
						text4 = text6.Substring(5);
					}
					if (string.IsNullOrEmpty(text5) && text6.StartsWith("SMTP:", StringComparison.Ordinal))
					{
						text5 = text6.Substring(5);
					}
				}
			}
			if (!string.IsNullOrEmpty(text3))
			{
				GetProfileField("SPS-SipAddress").SetUnvalidatedValue(text3);
			}
			if (!string.IsNullOrEmpty(text5))
			{
				GetProfileField("WorkEmail").SetUnvalidatedValue(text5);
			}
			else if (!string.IsNullOrEmpty(text4))
			{
				GetProfileField("WorkEmail").SetUnvalidatedValue(text4);
			}
		}
		catch
		{
		}
	}

	private void AutoFillOneProperty(ProfileSubtypeProperty prop, ResultPropertyCollection objProps, Dictionary<string, string> mossToADPropertyMap, UserFormat objPersonType)
	{
		try
		{
			if (!mossToADPropertyMap.TryGetValue(prop.Name, out var value))
			{
				return;
			}
			string[] propValues = Microsoft.Office.Server.UserProfiles.DS.GetPropValues(objProps, value);
			object[] array = (object[])Array.CreateInstance(typeof(object), propValues.Length);
			for (int i = 0; i < propValues.Length; i = checked(i + 1))
			{
				if (propValues[i] == null)
				{
					continue;
				}
				propValues[i] = propValues[i].Trim();
				if (propValues[i].Length > 0)
				{
					if (objPersonType != UserFormat.UNKNOWN)
					{
						DS_NAME_FORMAT formatOffered = ConvertFormat(objPersonType);
						DS_NAME_FORMAT formatDesired = DS_NAME_FORMAT.DS_NT4_ACCOUNT_NAME;
						propValues[i] = WindowsSecurity.TranslateUserName(propValues[i], formatOffered, formatDesired);
					}
					PropertyDataType propDataType = m_objManager.PropertyDataTypes[prop.CoreProperty.Type];
					array[i] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedValue(propValues[i], prop, propDataType, objPersonType, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
				}
			}
			if (prop.CoreProperty.IsMultivalued)
			{
				GetProfileField(prop.Name).SetUnvalidatedValues(array);
			}
			else
			{
				GetProfileField(prop.Name).SetUnvalidatedValue(array[0]);
			}
		}
		catch
		{
		}
	}

	private static DS_NAME_FORMAT ConvertFormat(UserFormat objFormat)
	{
		return objFormat switch
		{
			UserFormat.DisplayName => DS_NAME_FORMAT.DS_DISPLAY_NAME, 
			UserFormat.DistinguishedName => DS_NAME_FORMAT.DS_FQDN_1779_NAME, 
			UserFormat.GUID => DS_NAME_FORMAT.DS_UNIQUE_ID_NAME, 
			UserFormat.NTAccountName => DS_NAME_FORMAT.DS_NT4_ACCOUNT_NAME, 
			UserFormat.UserPrincipalName => DS_NAME_FORMAT.DS_USER_PRINCIPAL_NAME, 
			_ => DS_NAME_FORMAT.DS_UNKNOWN_NAME, 
		};
	}

	private static void CheckParameter(string strInput, string strName, int len)
	{
		if (strInput == null || strInput.Length <= 0 || strInput.Length > len)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Argument Exception: '{0}' can not be null or empty, and must be less than {1} characters.", new object[2] { strName, len }));
		}
	}

	internal static string GetUserName(string strAcctName)
	{
		if (string.IsNullOrEmpty(strAcctName))
		{
			return null;
		}
		if (SPClaimProviderManager.IsEncodedClaim(strAcctName))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(strAcctName);
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			if (issuerType == SPOriginalIssuerType.Windows)
			{
				return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(strAcctName);
			}
			return sPClaim.Value;
		}
		return GetUserAlias(strAcctName);
	}

	private static string GetUserAlias(string strAcctName)
	{
		int num = strAcctName.IndexOf('\\');
		checked
		{
			if (num >= 0)
			{
				return strAcctName.Substring(num + 1);
			}
			num = strAcctName.IndexOf('@');
			if (num >= 0)
			{
				return strAcctName.Substring(0, num);
			}
			num = strAcctName.IndexOf(':');
			if (num >= 0)
			{
				return strAcctName.Substring(num + 1);
			}
			return strAcctName;
		}
	}

	internal static string GetProviderName(string strAcctName)
	{
		string result = string.Empty;
		if (SPClaimProviderManager.IsEncodedClaim(strAcctName))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(strAcctName);
			result = sPClaim.OriginalIssuer;
		}
		return result;
	}

	private void Initialize()
	{
		Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidateAppCanRead();
		if (m_objManager == null)
		{
			throw new ArgumentNullException("UserProfileManager");
		}
		m_UserProfileFields = new Dictionary<string, UserProfileValueCollection>(50, StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		if (m_objManager.IsWithinProfileSync)
		{
			m_ViewerRights = AllViewerRights;
		}
	}

	private void RetrieveUser(string strAcct, Guid gAcct, byte[] bSid, long? recordId)
	{
		RetrieveUser(strAcct, gAcct, bSid, recordId, doNotResolveToMasterAccount: false, loadFullProfile: false);
	}

	private void RetrieveUser(string strAcct, Guid gAcct, byte[] bSid, long? recordId, bool loadFullProfile)
	{
		RetrieveUser(strAcct, gAcct, bSid, recordId, doNotResolveToMasterAccount: false, loadFullProfile);
	}

	private void RetrieveUser(long recordId, bool doNotResolveToMasterAccount)
	{
		RetrieveUser(null, Guid.Empty, null, recordId, doNotResolveToMasterAccount, loadFullProfile: false);
	}

	private void RetrieveUser(long recordId, bool doNotResolveToMasterAccount, bool loadUserProfile)
	{
		RetrieveUser(null, Guid.Empty, null, recordId, doNotResolveToMasterAccount, loadUserProfile);
	}

	private void CreatePlaceHolder(string strAcct)
	{
		using (new SPMonitoredScope("UserProfile.CreatePlaceHolder"))
		{
			using Microsoft.Office.Server.UserProfiles.Cache.UserData userData = new Microsoft.Office.Server.UserProfiles.Cache.UserData();
			userData.NTName = strAcct;
			userData.O15FirstRunExperience = -65505;
			userData.PersonalSiteCapabilities = 2;
			Load(userData);
		}
	}

	private void RetrieveUser(string strAcct, Guid gAcct, byte[] bSid, long? recordId, bool doNotResolveToMasterAccount, bool loadFullProfile, bool loadColleagueRecordIds = false, string strEmail = null)
	{
		if (loadFullProfile)
		{
			using (new SPMonitoredScope("UserProfile.RetrieveUserFullProfile", TraceSeverity.Medium))
			{
				using (new Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter(PCID.ProfilesLoadedFromDatabase, PCID.AverageLoadTimeProfileFromDatabase, PCID.BaseAverageLoadTimeProfileFromDatabase))
				{
					uint startTag = TaggingUtilities.ReserveTag(5592919u);
					uint successTag = TaggingUtilities.ReserveTag(5592920u);
					uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592921u);
					string scenarioName = "GetUserProfile_RetrieveUser_DB";
					using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
					using SqlCommand sqlCommand = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, "profile_GetUserProfileData");
					sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					if (gAcct != Guid.Empty)
					{
						sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = gAcct;
					}
					else
					{
						sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = DBNull.Value;
						sqlCommand.Parameters.Add("@AllowAlternateAccountName", SqlDbType.Bit).Value = doNotResolveToMasterAccount;
						sqlCommand.Parameters.Add("@bReturnColleagueIDs", SqlDbType.Bit).Value = loadColleagueRecordIds;
						if (!string.IsNullOrEmpty(strAcct))
						{
							sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = strAcct;
						}
						else if (bSid != null && bSid.Length > 0)
						{
							sqlCommand.Parameters.Add("@SID", SqlDbType.VarBinary, 512).Value = bSid;
						}
						else if (recordId.HasValue)
						{
							sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = recordId;
						}
						else
						{
							if (string.IsNullOrEmpty(strEmail))
							{
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6095183u), "RetrieveUser: All parameters passed to function are null/empty.");
								throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfile_cs8"));
							}
							sqlCommand.Parameters.Add("@Email", SqlDbType.NVarChar, 256).Value = strEmail;
						}
					}
					SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ViewerRights", SqlDbType.Int);
					if (1073741824 == m_ViewerRights && m_objManager.IgnoreUserPrivacy)
					{
						m_ViewerRights = AllViewerRights;
					}
					sqlParameter.Value = m_ViewerRights;
					if (1073741824 == m_ViewerRights)
					{
						sqlCommand.Parameters.Add("@ViewerNTName", SqlDbType.NVarChar, 400).Value = m_objManager.strCurrentAccountName;
					}
					try
					{
						using (SqlDataReader myReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
						{
							Load(myReader);
						}
						m_bDelayedLoading = false;
						sPReliabilityMonitor.Success();
						return;
					}
					catch (SqlException ex)
					{
						ULS.SendTraceTag(1869050486u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.RetrieveUser() Exception (UserId = '{0}'): {1}", m_Guid, ex);
						if (ex.Number == 3906)
						{
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5855438u), "RetrieveUser: Failed because SQL is in ReadOnly mode.  Exception caught " + ex.ToString() + ".  Exception thrown: UpdateReadOnlyDatabaseException(" + StringResourceManager.GetString("Exception_UserProfile_cs9") + ")");
							Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailureDatabaseReadOnly();
							throw new UpdateReadOnlyDatabaseException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
						}
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592922u), "RetrieveUser: Failed because of SQLException " + ex.ToString() + ".  Exception thrown UserProfileException(" + StringResourceManager.GetString("Exception_UserProfile_cs9") + ")");
						Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailRequest();
						throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(6095184u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.RetrieveUser() Exception (UserId = '{0}'): {1}", m_Guid, ex2);
						if (ex2 is UserNotFoundException ex3 && ex3.ProfileError != null && ex3.ProfileError == Microsoft.Office.Server.UserProfiles.UserProfileError.UserNotFoundInDatabase)
						{
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6095185u), ex3);
							Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.UsersNotFound();
						}
						else
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5855439u), "RetrieveUser: Failed because of Exception " + ex2.ToString());
							Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailRequest();
						}
						throw;
					}
				}
			}
		}
		using (new SPMonitoredScope("UserProfile.RetrieveUserFromCache", TraceSeverity.Medium))
		{
			using (new Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter(PCID.ProfilesLoadedFromService, PCID.AverageLoadTimeProfileFromService, PCID.BaseAverageLoadTimeProfileFromService))
			{
				uint startTag2 = TaggingUtilities.ReserveTag(5592923u);
				uint successTag2 = TaggingUtilities.ReserveTag(5592924u);
				uint unexpectedFailureTag2 = TaggingUtilities.ReserveTag(5592925u);
				string scenarioName2 = "GetUserProfile_RetrieveUser_Cache";
				using SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor(scenarioName2, startTag2, successTag2, unexpectedFailureTag2);
				try
				{
					Microsoft.Office.Server.UserProfiles.Cache.UserData userData = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetUserData(m_objManager, recordId, gAcct, strAcct, bSid, strEmail, doNotResolveToMasterAccount);
					Load(userData);
					sPReliabilityMonitor2.Success();
				}
				catch (UserNotFoundException ex4)
				{
					sPReliabilityMonitor2.ExpectedFailure(TaggingUtilities.ReserveTag(7119056u), ex4);
					Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.UsersNotFound();
					throw;
				}
				catch (Exception ex5)
				{
					sPReliabilityMonitor2.UnexpectedFailure(TaggingUtilities.ReserveTag(5855440u), "RetrieveUser_Cache: Failed because of Exception " + ex5.ToString());
					throw;
				}
			}
		}
	}

	/// <summary>Returns a value indicating whether the specified user is an owner of this user profile.</summary>
	/// <param name="possibleOwner"></param>
	public override bool IsProfileOwner(UserProfile possibleOwner)
	{
		return Equals(possibleOwner);
	}

	private bool IsUserSelf()
	{
		if (m_bIsSelf.HasValue)
		{
			return m_bIsSelf.Value;
		}
		m_bIsSelf = false;
		string text = (string)GetProfileField("SPS-MasterAccountName").Value;
		string accountName = AccountName;
		string strCurrentAccountName = m_objManager.strCurrentAccountName;
		if (string.IsNullOrEmpty(text))
		{
			if (StringSupport.StringCompareInvariantCulture(accountName, strCurrentAccountName, ignoreCase: true) == 0)
			{
				m_bIsSelf = true;
			}
		}
		else if (StringSupport.StringCompareInvariantCulture(accountName, strCurrentAccountName, ignoreCase: true) == 0 || StringSupport.StringCompareInvariantCulture(text, strCurrentAccountName, ignoreCase: true) == 0)
		{
			m_bIsSelf = true;
		}
		else
		{
			string[] multiloginAccounts = MultiloginAccounts;
			if (multiloginAccounts != null)
			{
				string[] array = multiloginAccounts;
				foreach (string firstString in array)
				{
					if (StringSupport.StringCompareInvariantCulture(firstString, strCurrentAccountName, ignoreCase: true) == 0)
					{
						m_bIsSelf = true;
						break;
					}
				}
			}
		}
		return m_bIsSelf.Value;
	}

	private void Load(Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		if (userData == null)
		{
			throw new ArgumentNullException("userData");
		}
		CheckParameter(userData.NTName, "userData.NTName", 400);
		m_bDelayedLoading = true;
		m_bLoadedFromUserData = true;
		set_ID(userData.UserID);
		set_SID(userData.SID);
		m_RecordId = userData.RecordID;
		base.ProfileSubtypeId = userData.ProfileSubtypeID;
		SetProfileFieldUnvalidatedValue("AccountName", userData.NTName, setDirty: false);
		if (!string.IsNullOrEmpty(userData.PreferredName))
		{
			SetProfileFieldUnvalidatedValue("PreferredName", userData.PreferredName, setDirty: false);
		}
		else
		{
			SetProfileFieldUnvalidatedValue("PreferredName", GetUserName(userData.NTName), setDirty: false);
		}
		SetProfileFieldUnvalidatedValue("WorkEmail", userData.Email, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-SipAddress", userData.SipAddress, setDirty: false);
		SetProfileFieldUnvalidatedValue("PictureURL", userData.PictureUrl, setDirty: false);
		SetProfileFieldUnvalidatedValue("Title", userData.Title, setDirty: false);
		SetProfileFieldUnvalidatedValue("Department", userData.Department, setDirty: false);
		SetProfileFieldUnvalidatedValue("PersonalSpace", userData.PersonalSpace, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PrivacyPeople", userData.IsPeopleListPublic, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PrivacyActivity", userData.FeedPrivacyActivity, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-FeedIdentifier", userData.FeedIdentifier, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-EmailOptin", userData.EmailOptin, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-StatusNotes", userData.StatusNote, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PictureTimestamp", userData.PictureTimestamp, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PicturePlaceholderState", userData.PicturePlaceholderState, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PictureExchangeSyncState", userData.PictureExchangeSyncState, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteCapabilities", userData.PersonalSiteCapabilities, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-O15FirstRunExperience", userData.O15FirstRunExperience, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteInstantiationState", userData.PersonalSiteInstantiationState, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteFirstCreationTime", userData.PersonalSiteFirstCreationTime, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteLastCreationTime", userData.PersonalSiteLastCreationTime, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteNumberOfRetries", userData.PersonalSiteNumberOfRetries, setDirty: false);
		SetProfileFieldUnvalidatedValue("SPS-PersonalSiteFirstCreationError", userData.PersonalSiteFirstCreationError, setDirty: false);
	}

	private void Load(SqlDataReader myReader)
	{
		Load(myReader, bFirstRead: true, firstReaderIsViewerRights: true, includeColleagueRecords: true);
	}

	private void Load(SqlDataReader myReader, bool bFirstRead, bool firstReaderIsViewerRights, bool includeColleagueRecords = false, bool includeLanguageAndRegionalSettings = false, bool shouldCloseReader = true)
	{
		if (firstReaderIsViewerRights)
		{
			myReader.Read();
			m_ViewerRights = myReader.GetInt32(0);
			myReader.NextResult();
		}
		if (bFirstRead && !myReader.Read())
		{
			throw new UserNotFoundException(Microsoft.Office.Server.UserProfiles.UserProfileError.UserNotFoundInDatabase);
		}
		long num = (m_RecordId = (long)myReader["RecordID"]);
		base.ProfileSubtypeId = (int)myReader["ProfileSubtypeID"];
		while (num == (long)myReader["RecordID"])
		{
			long propertyID = (long)myReader["PropertyId"];
			ProfileSubtypeProperty propertyById = base.Properties.GetPropertyById(propertyID);
			if (propertyById != null && !propertyById.CoreProperty.IsAuxiliary && propertyById.PrivacyPolicy != PrivacyPolicy.Disabled)
			{
				PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[propertyById.CoreProperty.Type];
				if (propertyDataType != null && !propertyById.IsSection)
				{
					Privacy privacy = Privacy.NotSet;
					Privacy privacy2 = propertyById.DefaultPrivacy;
					if (propertyById.UserOverridePrivacy)
					{
						object obj = myReader["Privacy"];
						if (obj != DBNull.Value)
						{
							privacy = (Privacy)obj;
							privacy2 = privacy;
						}
					}
					if ((includeLanguageAndRegionalSettings && Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsRegionalOrLanguageProperty(propertyById.Name)) || ((uint)m_ViewerRights & (uint)privacy2) != 0)
					{
						UserProfileValueCollection profileField = GetProfileField(propertyById.Name);
						if (!profileField.IsDirty)
						{
							profileField.SetPrivacy(privacy);
							object obj2 = myReader["PropertyVal"];
							if (obj2 == null || DBNull.Value == obj2)
							{
								if (profileField.Value != null && !profileField.Property.IsMultivalued)
								{
									profileField.ClearUnvalidated();
								}
							}
							else
							{
								if (propertyById.Name.Equals("UserProfile_GUID", StringComparison.OrdinalIgnoreCase))
								{
									m_Guid = (Guid)obj2;
								}
								if (propertyById.Name.Equals("SID", StringComparison.OrdinalIgnoreCase))
								{
									m_bSID = (byte[])obj2;
								}
								if (propertyById.CoreProperty.IsMultivalued)
								{
									object obj3 = CastUserPropertyFromDBObject(propertyById, propertyDataType, obj2, myReader);
									if (obj3 is Guid)
									{
										profileField.AddUnvalidatedValue((Guid)CastUserPropertyFromDBObject(propertyById, propertyDataType, obj2, myReader), setDirty: false);
									}
									else
									{
										profileField.AddUnvalidatedValue(obj3, setDirty: false);
									}
								}
								else
								{
									profileField.SetUnvalidatedValue(CastUserPropertyFromDBObject(propertyById, propertyDataType, obj2, myReader), setDirty: false);
								}
							}
						}
					}
				}
			}
			if (!myReader.Read())
			{
				if (!includeColleagueRecords && shouldCloseReader)
				{
					myReader.Close();
				}
				break;
			}
		}
		if (includeColleagueRecords)
		{
			if (myReader.NextResult())
			{
				m_colleagueRecordIds = new List<Microsoft.Office.Server.UserProfiles.ColleagueData>();
				if (myReader.HasRows)
				{
					while (myReader.Read())
					{
						Microsoft.Office.Server.UserProfiles.ColleagueData colleagueData = Microsoft.Office.Server.UserProfiles.PrivacyItemLoader.GetColleagueData(myReader, null, null);
						m_colleagueRecordIds.Add(colleagueData);
					}
				}
			}
			if (shouldCloseReader && !myReader.IsClosed)
			{
				myReader.Close();
			}
		}
		string text = (string)GetProfileField("PreferredName").Value;
		if (text == null || text.Length == 0)
		{
			ULS.SendTraceTag(4469651u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.Load(...) Preferred name is NULL. Looking based on accountname = '{0}' for RecordId = {1} in PartitionId = {2}", AccountName, num, m_objManager.PartitionID);
			GetProfileField("PreferredName").SetUnvalidatedValue(GetUserName(AccountName));
		}
	}

	private void initializeNoValueProperties(long[] propertyIDs)
	{
		if (propertyIDs == null)
		{
			return;
		}
		ProfileSubtypePropertyManager properties = base.Properties;
		foreach (long propertyID in propertyIDs)
		{
			ProfileSubtypeProperty propertyById = properties.GetPropertyById(propertyID);
			if (propertyById != null)
			{
				GetProfileField(propertyById.Name);
			}
		}
	}

	private object CastUserPropertyFromDBObject(ProfileSubtypeProperty property, PropertyDataType propDataType, object propVal, SqlDataReader myReader)
	{
		object result = null;
		switch (propDataType.StorageType)
		{
		case PropertyDataType.StorageTypes.Simple:
			if (propVal == DBNull.Value)
			{
				break;
			}
			if (propDataType.SqlType == "varbinary" && property.Name == "SID")
			{
				result = propVal;
				m_bSID = (byte[])propVal;
			}
			else if (propDataType.IsURL)
			{
				try
				{
					propVal = ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(propVal.ToString()));
				}
				catch
				{
				}
				result = propVal;
			}
			else if (propDataType.SqlType == "bit")
			{
				result = propVal.Equals(1) || propVal.Equals(true);
			}
			else if (propDataType.Name == "timezone")
			{
				int num = (int)propVal;
				foreach (SPTimeZone globalTimeZone in SPRegionalSettings.GlobalTimeZones)
				{
					if (globalTimeZone.ID == num)
					{
						result = globalTimeZone;
						break;
					}
				}
			}
			else if (string.Equals(property.Name, "SPS-CalendarType") || string.Equals(property.Name, "SPS-AltCalendarType"))
			{
				try
				{
					result = (((SPCalendarType)propVal != SPCalendarType.None) ? propVal : ((object)SPCalendarType.Gregorian));
				}
				catch
				{
					result = propVal;
				}
			}
			else
			{
				result = propVal;
			}
			break;
		case PropertyDataType.StorageTypes.BLOB:
			if (myReader["Blob"] != DBNull.Value)
			{
				result = (byte[])myReader["Blob"];
			}
			break;
		case PropertyDataType.StorageTypes.Text:
			if (myReader["Text"] != DBNull.Value)
			{
				result = myReader["Text"];
			}
			break;
		}
		return result;
	}

	internal static SqlCommand GetOneSqlCommandForBlobData(CoreProperty prop, PropertyDataType propDataType, UserProfileValueCollection upvcProperty, UserProfile userProfile, out SqlSession sqlSession)
	{
		Guid iD = userProfile.ID;
		string value = userProfile["AccountName"].Value.ToString();
		sqlSession = userProfile.m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(userProfile.PartitionID, out var dbSchema);
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateUserProfileBlobData");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = userProfile.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		switch (propDataType.StorageType)
		{
		case PropertyDataType.StorageTypes.Simple:
			if (propDataType.SqlType == "varbinary")
			{
				if (iD == Guid.Empty)
				{
					sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = DBNull.Value;
				}
				else
				{
					sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = iD;
				}
				sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = value;
				sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 250).Value = prop.Name;
				if (prop.Name == "SID")
				{
					sqlCommand.Parameters.Add("@PropertyValVarbinary", SqlDbType.VarBinary, prop.Length).Value = userProfile.BinaryID;
				}
				else
				{
					sqlCommand.Parameters.Add("@PropertyValVarbinary", SqlDbType.VarBinary, prop.Length).Value = upvcProperty.Value;
				}
				break;
			}
			goto default;
		case PropertyDataType.StorageTypes.Text:
			sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = iD;
			sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = value;
			sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 250).Value = prop.Name;
			sqlCommand.Parameters.Add("@PropertyValText", SqlDbType.NVarChar).Value = upvcProperty.Value;
			break;
		case PropertyDataType.StorageTypes.BLOB:
			sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = iD;
			sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = value;
			sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 250).Value = prop.Name;
			sqlCommand.Parameters.Add("@PropertyValText", SqlDbType.NVarChar).Value = upvcProperty.Value;
			break;
		default:
			sqlCommand.Dispose();
			sqlCommand = null;
			break;
		}
		return sqlCommand;
	}

	private void GetOrCreateProfile()
	{
		string scenarioName = "UPA_GetOrCreateProfile";
		uint startTag = TaggingUtilities.ReserveTag(6045974u);
		uint successTag = TaggingUtilities.ReserveTag(6045975u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6045976u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionId", PartitionID);
		dictionary.Add("CorrelationID", ULS.CorrelationGet());
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Engagement, dictionary);
		UserProfileValueCollection profileField = GetProfileField("AccountName");
		string text = (string)profileField.Value;
		if (string.IsNullOrEmpty(text) || BinaryID == null)
		{
			string text2 = StringResourceManager.GetString("Exception_UserProfile_cs28");
			sPReliabilityMonitor.UnexpectedFailure("GetOrCreateProfile: account name or SID are null.  Exception thrown: CommitFailedException(" + text2 + ")");
			throw new CommitFailedException(text2);
		}
		UserProfileValueCollection profileField2 = GetProfileField("SID");
		UserProfileValueCollection value = null;
		m_UserProfileFields.TryGetValue("ADGuid", out value);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_sr_UserRecordID");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@SID", SqlDbType.VarBinary, 512);
			sqlParameter.Direction = ParameterDirection.InputOutput;
			sqlParameter.Value = BinaryID;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@ADGuid", SqlDbType.VarBinary, 128);
			sqlParameter2.Direction = ParameterDirection.InputOutput;
			sqlParameter2.Value = ((value != null && value.Value != null) ? value.Value : DBNull.Value);
			SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400);
			sqlParameter3.Direction = ParameterDirection.InputOutput;
			sqlParameter3.Value = text;
			SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt);
			sqlParameter4.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter5 = sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier);
			sqlParameter5.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter6 = sqlCommand.Parameters.Add("@ProfileSubtypeID", SqlDbType.Int);
			if (base.ProfileSubtypeId == 0)
			{
				sqlParameter6.Direction = ParameterDirection.Output;
			}
			else
			{
				sqlParameter6.Direction = ParameterDirection.InputOutput;
				sqlParameter6.Value = base.ProfileSubtypeId;
			}
			SqlParameter sqlParameter7 = sqlCommand.Parameters.Add("@bNewUser", SqlDbType.TinyInt);
			sqlParameter7.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				if (base.ProfileSubtypeId == 0)
				{
					base.ProfileSubtypeId = (int)sqlParameter6.Value;
				}
				else if (base.ProfileSubtypeId != (int)sqlParameter6.Value)
				{
					string text3 = StringResourceManager.GetString("Exception_UserProfile_cs11");
					sPReliabilityMonitor.UnexpectedFailure("GetOrCreateProfile: wrong profile subtype.  Exception thrown: UserProfileException(" + text3 + ")");
					throw new UserProfileException(text3);
				}
				m_RecordId = (long)sqlParameter4.Value;
				set_ID((Guid)sqlParameter5.Value);
				creationType = (CreationType)(byte)sqlParameter7.Value;
			}
			catch (SqlException ex)
			{
				string text4 = StringResourceManager.GetString("Exception_UserProfile_cs11");
				dictionary.Add("SID", BinaryID);
				dictionary.Add("ADGuid", value?.Value);
				ULS.SendTraceTag(1869050488u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetOrCreateProfile() (accountName = '{0}'): {1}", text, ex);
				if (ex.Number == 3906)
				{
					sPReliabilityMonitor.UnexpectedFailure(string.Concat("GetOrCreateProfile: SQL ReadOnly Exception has been thrown.  Exception caught: ", ex, "Exception thrown: UpdateReadOnlyDatabaseException(", text4, ")"));
					throw new UpdateReadOnlyDatabaseException(text4);
				}
				sPReliabilityMonitor.UnexpectedFailure(string.Concat("GetOrCreateProfile: SQL Exception has been thrown.  Exception caught: ", ex, "Exception thrown: UserProfileException(", text4, ")"));
				throw new UserProfileException(text4);
			}
			profileField.IsDirty = false;
			if (creationType == CreationType.NewUser)
			{
				m_bDelayedLoading = false;
				profileField2.IsDirty = false;
				if (value != null)
				{
					value.IsDirty = false;
				}
				InitNewProfile();
			}
			else
			{
				string text5 = (string)sqlParameter3.Value;
				if (string.CompareOrdinal(text, text5) != 0)
				{
					profileField.SetUnvalidatedValue(text5, setDirty: false);
					set_SID((byte[])sqlParameter.Value);
					profileField2.IsDirty = false;
				}
				else if (Microsoft.Office.Server.UserProfiles.Helpers.SIDEquals(BinaryID, (byte[])sqlParameter.Value))
				{
					profileField2.IsDirty = false;
				}
				if (sqlParameter2.Value != DBNull.Value)
				{
					if (value == null)
					{
						SetProfileFieldUnvalidatedValue("ADGuid", sqlParameter2.Value, setDirty: false);
					}
					else if (Microsoft.Office.Server.UserProfiles.Helpers.SIDEquals((byte[])value.Value, (byte[])sqlParameter2.Value))
					{
						value.IsDirty = false;
					}
				}
			}
		}
		sPReliabilityMonitor.Success(dictionary);
	}

	private void InitNewProfile()
	{
		UserProfileValueCollection profileField = GetProfileField("PreferredName");
		if (string.IsNullOrWhiteSpace((string)profileField.Value))
		{
			profileField.SetUnvalidatedValue(GetUserName(AccountName));
		}
		SetProfileFieldUnvalidatedValue("SPS-PrivacyPeople", Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetDefaultValueForPeoplePrivacyProperty(PrivacyPolicyManager.GetInstance(m_objManager)), setDirty: true);
		SetProfileFieldUnvalidatedValue("SPS-PrivacyActivity", (int)Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetDefaultValueForActivityPrivacyProperty(PrivacyPolicyManager.GetInstance(m_objManager)), setDirty: true);
	}

	internal bool DisableSocialPreferences()
	{
		bool result = false;
		if (!int.TryParse(this["SPS-EmailOptin"].Value.ToString(), out var result2) || result2 != 126)
		{
			ULS.SendTraceTag(4837846u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DisableSocialPreferences: updating SPS-EmailOptin");
			SetProfileFieldUnvalidatedValue("SPS-EmailOptin", 126, setDirty: true);
			result = true;
		}
		if (!bool.TryParse(this["SPS-PrivacyPeople"].Value.ToString(), out var result3) || result3)
		{
			ULS.SendTraceTag(4837847u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DisableSocialPreferences: updating SPS-PrivacyPeople");
			SetProfileFieldUnvalidatedValue("SPS-PrivacyPeople", false, setDirty: true);
			result = true;
		}
		if (!int.TryParse(this["SPS-PrivacyActivity"].Value.ToString(), out var result4) || result4 != 0)
		{
			ULS.SendTraceTag(4837848u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DisableSocialPreferences: updating SPS-PrivacyActivity");
			SetProfileFieldUnvalidatedValue("SPS-PrivacyActivity", 0, setDirty: true);
			result = true;
		}
		return result;
	}

	internal void ChangeAccountNameIfDifferent(string newAccountName, bool fullMigration)
	{
		string text = AccountName;
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, m_objManager.PartitionID))
		{
			text = GetUnmangledAccountName() ?? text;
		}
		if (string.Compare(text, newAccountName, StringComparison.OrdinalIgnoreCase) != 0)
		{
			MigrateUser(newAccountName, fullMigration);
		}
	}

	internal void MigrateUser(string newAccountName, bool fullMigration)
	{
		string scenarioName = "UPA_MigrateUser";
		uint startTag = TaggingUtilities.ReserveTag(6045977u);
		uint successTag = TaggingUtilities.ReserveTag(6045978u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6045979u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", PartitionID);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Engagement, dictionary);
		UserProfileValueCollection profileField = GetProfileField("AccountName");
		string text = profileField.Value.ToString();
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, m_objManager.PartitionID))
		{
			text = GetUnmangledAccountName() ?? text;
		}
		Guid partitionID = PartitionID;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = UserProfileManager.UserProfileApplicationProxy;
		if (userProfileApplicationProxy.GetUserProfileApplication() == null)
		{
			ULS.SendTraceTag(2388374u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Trying to run a full migration on content farm, which is not supported. Switching to partial migration.");
			fullMigration = false;
		}
		using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSiteSubscriptionId(partitionID), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
		{
			try
			{
				if (fullMigration)
				{
					ULS.SendTraceTag(2388375u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Running a full migration of account '{0}' to '{1}'.", text, newAccountName);
					bool enforceSidHistory = false;
					if (partitionID != SPServiceApplicationUtilities.DefaultPartitionId && SPClaimProviderManager.IsEncodedClaim(newAccountName))
					{
						SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(newAccountName);
						SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
						enforceSidHistory = issuerType != SPOriginalIssuerType.Windows;
					}
					SPFarm.Local.MigrateUserAccount(partitionID, text, newAccountName, enforceSidHistory);
				}
				else
				{
					ULS.SendTraceTag(2388376u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Running a partial migration of account '{0}' to '{1}'. You may need to run stsadm -o migrateuser to complete the migration.", text, newAccountName);
					byte[] sidFromAccount = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(userProfileApplicationProxy, partitionID, newAccountName, IsWindowsAccountName(newAccountName));
					string migratedPersonalSiteReaders = Microsoft.Office.Server.Administration.AccountMigrationManager.GetMigratedPersonalSiteReaders(UserProfileManager.PersonalSiteReaders, text, newAccountName);
					Microsoft.Office.Server.Administration.AccountMigrationManager.MigrateOneAccount(userProfileApplicationProxy, partitionID, text, SID(), newAccountName, sidFromAccount, migratedPersonalSiteReaders);
				}
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					string message = string.Concat("UserProfile::MigrateUser(old: '", text, "', new: '", newAccountName, "'): Failed with exception: ", ex, ".");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6045980u), message, dictionary);
					throw;
				}
				string text2 = string.Format(CultureInfo.CurrentCulture, "Exception while trying to migrate account '{0}' to '{1}'", new object[2] { text, newAccountName });
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6045981u), string.Concat("UserProfile::MigrateUser: ", text2, "Exception caught: ", ex, ".  Exception thrown: UserProfileException(", text2, ")"), dictionary);
				ULS.SendTraceTag(305110u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}: {1}.", text2, ex);
				throw new UserProfileException(text2 + '.', ex);
			}
		}
		SetAccountNameAndSid(newAccountName);
		sPReliabilityMonitor.Success(dictionary);
	}

	internal void SetAccountNameAndSid(string accountName)
	{
		UserProfileValueCollection profileField = GetProfileField("AccountName");
		profileField.SetUnvalidatedValue(accountName, setDirty: false);
		set_SID();
	}

	private void UpdateBlobProfile(bool bBypassCanary)
	{
		int num = 0;
		int num2 = 0;
		bool flag = false;
		checked
		{
			try
			{
				foreach (UserProfileValueCollection value in m_UserProfileFields.Values)
				{
					if (!value.IsDirty)
					{
						continue;
					}
					CoreProperty coreProperty = value.ProfileSubtypeProperty.CoreProperty;
					PropertyDataType propDataType = m_objManager.PropertyDataTypes[coreProperty.Type];
					if (!bBypassCanary)
					{
						SPUtility.ValidateFormDigest();
					}
					SqlSession sqlSession;
					using SqlCommand sqlCommand = GetOneSqlCommandForBlobData(coreProperty, propDataType, value, this, out sqlSession);
					if (sqlCommand == null)
					{
						continue;
					}
					using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
					sqlDataReader.Read();
					num2++;
					num += (int)sqlDataReader["UpdateCount"];
					if (m_Guid == Guid.Empty)
					{
						m_Guid = (Guid)sqlDataReader["UserID"];
						m_RecordId = (long)sqlDataReader["RecordID"];
						flag = true;
					}
				}
				if (flag)
				{
					set_ID(m_Guid);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(2135959u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.UpdateBlobProfile() (UserId = '{0}'): {1}", m_Guid, ex);
				if (ex.Number == 3906)
				{
					throw new UpdateReadOnlyDatabaseException(StringResourceManager.GetString("Exception_UserProfile_cs11"));
				}
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs11"));
			}
			if (num2 - num > 0)
			{
				throw new CommitPartialException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs12"), new object[2] { num2, num }));
			}
		}
	}

	private void UpdateProfile(Microsoft.Office.Server.UserProfiles.UserProfileUpdateWrapper update, bool bBypassCanary)
	{
		string value = update.GenerateXml();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateUserProfileData");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@UpdatePropertyList", SqlDbType.Xml).Value = value;
		if (!bBypassCanary)
		{
			SPUtility.ValidateFormDigest();
		}
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			if ((int)sqlDataReader["ERROR"] > 0)
			{
				throw new CommitFailedException(StringResourceManager.GetString("Exception_UserProfile_cs14"));
			}
			if ((int)sqlDataReader["XMLUpdateUserErr"] > 0)
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfile_cs15"));
			}
			if ((int)sqlDataReader["XMLUpdatePropertyErr"] > 0)
			{
				throw new CommitPartialException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_UpdateProfile_PartialSuccess"), new object[3]
				{
					update.PropertyCount,
					sqlDataReader["UpdatePropertyCount"],
					sqlDataReader["XMLUpdatePropertyErr"]
				}));
			}
			if (m_RecordId == 0)
			{
				m_RecordId = (long)sqlDataReader["NEWRECORDID"];
			}
			if (!m_objManager.IsWithinProfileSync)
			{
				Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID).UpdateSingleNode(this);
			}
		}
		catch (CommitFailedException)
		{
			throw;
		}
		catch (UserNotFoundException)
		{
			throw;
		}
		catch (CommitPartialException)
		{
			throw;
		}
		catch (SqlException ex4)
		{
			CleanUpdateProfileException(bBypassCanary);
			ULS.SendTraceTag(1667672u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.Commit: SqlException thrown when saving user profile for user ID '{0}': {1}.", m_Guid, ex4);
			ULSEvent.eventSpsCommitUserProfileFailure.Send(m_Guid.ToString(), ex4.ToString());
			if (ex4.Number == 3906)
			{
				throw new UpdateReadOnlyDatabaseException(StringResourceManager.GetString("Exception_UserProfile_cs13"));
			}
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs13"));
		}
		catch (Exception ex5)
		{
			CleanUpdateProfileException(bBypassCanary);
			ULS.SendTraceTag(1869050490u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.Commit: Failed to save user profile for user ID '{0}': {1}.", m_Guid, ex5);
			ULSEvent.eventSpsCommitUserProfileFailure.Send(m_Guid.ToString(), ex5.ToString());
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs13"));
		}
	}

	internal void CleanUpdateProfileException(bool bBypassCanary)
	{
		try
		{
			switch (creationType)
			{
			case CreationType.NewUser:
				m_objManager.RemoveUserProfileBase(m_Guid, bBypassCanary);
				break;
			case CreationType.UndeletedUser:
				QueueForDeletion();
				break;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869050489u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.Commit: Failed to clean up partially created user profile for user ID '{0}': {1}.", m_Guid, ex);
		}
	}

	internal void QueueForDeletion()
	{
		try
		{
			Exception ex;
			string text = SPUtility.TryGetStringFromBinaryUserId(BinaryID, out ex);
			if (ex != null)
			{
				text = "UNKNOWN";
				ULS.SendTraceTag(6045982u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfile.QueueForDeletion: Could not retrieve the PUID for user profile: {0}", ex);
			}
			ULS.SendTraceTag(6045983u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.QueueForDeletion: About to mark User profile (ID '{0}', AccountName '{1}', PUID '{2}') for deletion.", m_Guid, AccountName, text);
			string commandText = (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, m_objManager.PartitionID) ? "profile_MarkUserForDeletion_fltUserProfileUPNRenaming" : "profile_MarkUserForDeletion");
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_objManager.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, commandText);
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_objManager.PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = base.RecordId;
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(6045984u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.QueueForDeletion: User profile (ID '{0}', AccountName '{1}', PUID '{2}') was marked for deletion.", m_Guid, AccountName, text);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6045985u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.QueueForDeletion: Error while marking user profile (RecordID {0}) for deletion: {1}", base.RecordId, ex2);
			throw;
		}
	}

	private string GetClaimsFormattedAccountName(string strAccountName)
	{
		if (string.IsNullOrEmpty(strAccountName))
		{
			ULS.SendTraceTag(6111697u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetClaimsFormattedAccountName: existing account name is null or empty.");
			throw new ArgumentNullException("strAccountName");
		}
		try
		{
			ProfileValueCollectionBase profileValueCollection = GetProfileValueCollection("SPS-ClaimID");
			if (profileValueCollection == null)
			{
				ULS.SendTraceTag(6111698u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID property has no value, so using original account name.", strAccountName);
				return strAccountName;
			}
			ProfileValueCollectionBase profileValueCollection2 = GetProfileValueCollection("SPS-ClaimProviderType");
			if (profileValueCollection2 == null)
			{
				ULS.SendTraceTag(6111699u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimProviderType property has no value, so using original account name.", strAccountName);
				return strAccountName;
			}
			string text = profileValueCollection.Value as string;
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(6111700u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID property for the profile is null or an empty string, so using original account name.", strAccountName);
				return strAccountName;
			}
			string text2 = profileValueCollection2.Value as string;
			if (string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceTag(6111701u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID property for the profile is '{1}', but ClaimProviderType is null or an empty string.", strAccountName, text);
				throw new ArgumentException("propValClaimProviderType");
			}
			if (string.Compare(text2, ClaimsProviderConstants.Windows, StringComparison.OrdinalIgnoreCase) == 0)
			{
				ULS.SendTraceTag(6111702u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID property for the profile is '{1}', but ClaimProviderType is 'Windows', so using original account name.", strAccountName, text);
				return strAccountName;
			}
			string text3 = null;
			try
			{
				ProfileValueCollectionBase profileValueCollection3 = GetProfileValueCollection("SPS-ClaimProviderID");
				if (profileValueCollection3 != null)
				{
					text3 = profileValueCollection3.Value as string;
					ULS.SendTraceTag(6111703u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID is '{1}', ClaimProviderType is '{2}', ClaimProviderID is '{3}'.", strAccountName, text, text2, text3 ?? "{NULL}");
				}
				else
				{
					ULS.SendTraceTag(6111704u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID is '{1}', ClaimProviderType is '{2}', but ClaimProviderID property has no value.", strAccountName, text, text2);
				}
			}
			catch (PropertyNotDefinedException)
			{
				ULS.SendTraceTag(6111705u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID is '{1}', ClaimProviderType is '{2}', but ClaimProviderID property is not found.", strAccountName, text, text2);
			}
			return UserProfileManager.GetFormattedUserNameFromClaim(text, text3, text2);
		}
		catch (PropertyNotDefinedException ex2)
		{
			ULS.SendTraceTag(6111706u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.GetClaimsFormattedAccountName(AccountName '{0}'): ClaimID or ClaimProviderType property is not found, so using original account name. Exception: {1}", strAccountName, ex2);
			return strAccountName;
		}
	}

	internal bool IsAccountNameMangled()
	{
		string accountName = AccountName;
		string mangleSuffix = GetMangleSuffix();
		return accountName.EndsWith(mangleSuffix, StringComparison.OrdinalIgnoreCase);
	}

	private string GetMangleSuffix()
	{
		return "-DELETED-" + ID.ToString("D");
	}

	internal string GetUnmangledAccountName()
	{
		if (!IsAccountNameMangled())
		{
			return null;
		}
		string mangleSuffix = GetMangleSuffix();
		string accountName = AccountName;
		return accountName.Remove(checked(accountName.Length - mangleSuffix.Length));
	}

	internal override void BulkPropertiesUpdate(long importExportId, Hashtable properties, string accountName)
	{
		string text = AccountName;
		bool flag = false;
		bool flag2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, m_objManager.PartitionID);
		if (flag2)
		{
			flag = IsAccountNameMangled();
			if (flag)
			{
				text = GetUnmangledAccountName();
			}
		}
		bool flag3 = false;
		bool flag4 = false;
		if (string.IsNullOrEmpty(accountName) || (accountName.IndexOf("CN=", 0, StringComparison.OrdinalIgnoreCase) >= 0 && accountName.IndexOf("DC=", 0, StringComparison.OrdinalIgnoreCase) > 0))
		{
			accountName = text;
			flag4 = true;
		}
		GetProfileValueCollection("SPS-SavedAccountName").SetUnvalidatedValue(accountName);
		foreach (DictionaryEntry property in properties)
		{
			string text2 = (string)property.Key;
			if (string.Compare(text2, "domain", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "PictureURL", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "FilterOutUserCreation", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "DCId", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "SPS-SavedAccountName", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "SPS-SavedSID", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(text2, "SPO-IsSPO", StringComparison.OrdinalIgnoreCase) == 0)
			{
				continue;
			}
			if (string.Compare(text2, "SID", StringComparison.OrdinalIgnoreCase) == 0)
			{
				flag3 = true;
				text2 = "SPS-SavedSID";
			}
			List<object> list = (List<object>)property.Value;
			if (string.Compare(text2, "AccountName", StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (flag4 && list != null && list.Count >= 0)
				{
					accountName = (string)list[0];
				}
				continue;
			}
			try
			{
				ProfileValueCollectionBase profileValueCollection = GetProfileValueCollection(text2);
				PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[profileValueCollection.ProfileSubtypeProperty.CoreProperty.Type];
				if (propertyDataType.IsPerson)
				{
					if (list == null)
					{
						list = new List<object>();
					}
					if (list.Count == 0)
					{
						list.Add(null);
					}
					UpdateProfileImportStagingPersonProperty(importExportId, profileValueCollection.ProfileSubtypeProperty.TypeProperty, list.ToArray());
					continue;
				}
				List<object> list2 = new List<object>();
				if (list != null)
				{
					foreach (object item in list)
					{
						try
						{
							object obj = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedSingleValue(item, profileValueCollection.ProfileSubtypeProperty, propertyDataType, m_objManager.AccountNameFormat, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
							if (obj != null)
							{
								list2.Add(obj);
							}
						}
						catch (PropertyInvalidFormatException ex)
						{
							ULS.SendTraceTag(1714778160u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while updating properties for '{0}': Property: {1}, Exception: {2}.", AccountName, text2, ex);
						}
						catch (PropertyInvalidValueException ex2)
						{
							ULS.SendTraceTag(1714778162u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while updating properties for '{0}': Property: {1}, Exception {2}.", AccountName, text2, ex2);
						}
					}
				}
				profileValueCollection.SetUnvalidatedValues(list2.ToArray());
			}
			catch (PropertyNotDefinedException ex3)
			{
				if (UserProfileManager.UserProfileApplicationProxy.NoILMUsed)
				{
					ULS.SendTraceTag(1120132u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Exception while updating properties for '{0}': Property: {1}, Exception {2}.", AccountName, text2, ex3);
				}
				else
				{
					ULS.SendTraceTag(1120133u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while updating properties for '{0}': Property: {1}, Exception {2}.", AccountName, text2, ex3);
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1664641141u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while updating properties for '{0}': Property: {1}, Exception {2}.", AccountName, text2, ex4);
			}
		}
		string claimsFormattedAccountName = GetClaimsFormattedAccountName(accountName);
		bool flag5 = string.Compare(text, claimsFormattedAccountName, StringComparison.OrdinalIgnoreCase) != 0;
		if (flag3 && !flag5 && !SPClaimProviderManager.IsEncodedClaim(claimsFormattedAccountName))
		{
			ProfileValueCollectionBase profileValueCollection2 = GetProfileValueCollection("SPS-SavedSID");
			m_bSID = profileValueCollection2.Value as byte[];
			ProfileValueCollectionBase profileValueCollection3 = GetProfileValueCollection("SID");
			profileValueCollection3.SetUnvalidatedValue(m_bSID);
		}
		if (flag2 ? (!flag5 && (string.CompareOrdinal(text, claimsFormattedAccountName) != 0 || flag)) : (!flag5 && string.CompareOrdinal(text, claimsFormattedAccountName) != 0))
		{
			ProfileValueCollectionBase profileValueCollection4 = GetProfileValueCollection("AccountName");
			profileValueCollection4.SetUnvalidatedValue(claimsFormattedAccountName);
		}
		CreationType creationType = this.creationType;
		Commit();
		this.creationType = creationType;
		try
		{
			if (properties.ContainsKey("PictureURL"))
			{
				List<object> list3 = (List<object>)properties["PictureURL"];
				if (list3.Count > 0)
				{
					Microsoft.Office.Server.UserProfiles.UserProfileGlobal.SaveImportedPictureToLibrary(UserProfileManager, base.RecordId, list3[0] as byte[]);
				}
				else
				{
					RemoveProfilePictures();
				}
			}
		}
		catch (Exception ex5)
		{
			CleanUpdateProfileException(bBypassCanary: true);
			string text3 = string.Format(CultureInfo.CurrentCulture, "Exception while saving picture for '{0}'", new object[1] { AccountName });
			ULS.SendTraceTag(305109u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}: {1}.", text3, ex5);
			throw new UserProfileException(text3 + '.', ex5);
		}
		if (!flag5)
		{
			return;
		}
		try
		{
			if (flag2)
			{
				using (new UserOperationContextScope(UserOperationContext.Create(ignoreCache: true)))
				{
					MigrateUser(claimsFormattedAccountName, fullMigration: true);
					return;
				}
			}
			MigrateUser(claimsFormattedAccountName, fullMigration: true);
		}
		catch (Exception)
		{
			CleanUpdateProfileException(bBypassCanary: true);
			throw;
		}
	}

	internal void RenameProfilePictureFiles(bool allowUnsafeUpdates = false)
	{
		if (!PictureImportEnabled)
		{
			return;
		}
		string text = GenerateFileName(bCollision: false);
		UserProfileValueCollection userProfileValueCollection = this["PictureURL"];
		string text2 = null;
		if (userProfileValueCollection != null)
		{
			text2 = (string)this["PictureURL"].Value;
		}
		if (string.IsNullOrWhiteSpace(text2))
		{
			return;
		}
		Uri uri = new Uri(text2);
		if (uri.AbsolutePath.IndexOf(text + "_MThumb", StringComparison.OrdinalIgnoreCase) == -1)
		{
			ULS.SendTraceTag(4231692u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameProfilePictureFiles: Renaming profile pictures of user {0}, PictureUrl = {1}.", AccountName, text2);
			string newMediumPictureUrl = string.Empty;
			if (!MoveUserProfilePictureFiles(this, text2, text, allowUnsafeUpdates, out newMediumPictureUrl))
			{
				newMediumPictureUrl = string.Empty;
				ULS.SendTraceTag(4231693u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "RenameProfilePictureFiles: Failed to rename the pictures, setting empty value for PictureUrl of user {0}.", AccountName);
			}
			this["PictureURL"].Value = newMediumPictureUrl;
			Commit(allowUnsafeUpdates);
			ULS.SendTraceTag(4231694u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameProfilePictureFiles:Renamed the profile picture files of user: {0}, PictureURL: {1}.", AccountName, newMediumPictureUrl);
		}
	}

	private static bool MoveUserProfilePictureFiles(UserProfile userProfile, string mediumPictureUrl, string baseFilename, bool allowUnsafeUpdates, out string newMediumPictureUrl)
	{
		bool result = false;
		newMediumPictureUrl = string.Empty;
		try
		{
			using SPSite sPSite = new SPSite(userProfile.UserProfileManager.MySiteHostUrl);
			using SPWeb sPWeb = sPSite.RootWeb;
			using Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle safeSPFolderHandle = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetOrCreatePictureFolder(userProfile.UserProfileManager.MySiteHostUrl, ProfileType.User, createIfNotFound: true);
			if (safeSPFolderHandle.Folder != null && !string.IsNullOrWhiteSpace(safeSPFolderHandle.Folder.Url))
			{
				sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
				string url = safeSPFolderHandle.Folder.Url;
				string pictureUrl = mediumPictureUrl.Replace("_MThumb", "_LThumb");
				string pictureUrl2 = mediumPictureUrl.Replace("_MThumb", "_SThumb");
				MovePictureFile(pictureUrl, baseFilename, "_LThumb", sPWeb, url);
				MovePictureFile(pictureUrl2, baseFilename, "_SThumb", sPWeb, url);
				newMediumPictureUrl = MovePictureFile(mediumPictureUrl, baseFilename, "_MThumb", sPWeb, url);
				newMediumPictureUrl = safeSPFolderHandle.Folder.ParentWeb.Site.MakeFullUrl(newMediumPictureUrl);
				result = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4231695u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MoveUserProfilePictureFiles: Failed to rename the profile picture files of user {0}. Exception: {1}.", userProfile.AccountName, ex);
		}
		return result;
	}

	private static string MovePictureFile(string pictureUrl, string baseFileName, string profileImageSuffix, SPWeb web, string profilePictureFolderUrl)
	{
		string empty = string.Empty;
		SPFile file = web.GetFile(pictureUrl);
		if (file.Exists)
		{
			file.MoveTo(UrlUtility.EnsureTrailingSlash(profilePictureFolderUrl) + baseFileName + profileImageSuffix + file.Name.Substring(file.Name.IndexOf(".", StringComparison.OrdinalIgnoreCase)));
			return file.Url;
		}
		ULS.SendTraceTag(4231696u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MoveUserProfilePictureFiles: Couldn't get profile picture file {0}.", pictureUrl);
		throw new ArgumentException("PictureUrl is not valid, unable to get file.");
	}

	internal override void RemoveProfile(long importExportId)
	{
		string accountName = AccountName;
		try
		{
			QueueForDeletion();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6045986u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "RemoveProfile(AccountName '{0}'): Exception while migrating profile or marking user for deletion: {1}.", accountName, ex);
			throw;
		}
	}

	internal void RemoveProfilePictures()
	{
		UserProfileValueCollection userProfileValueCollection = this["PictureURL"];
		string text = (string)userProfileValueCollection.Value;
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		using (SPSite sPSite = new SPSite(UserProfileManager.MySiteHostUrl))
		{
			using SPWeb sPWeb = sPSite.RootWeb;
			List<string> list = new List<string>();
			list.Add(text);
			list.Add(text.Replace("_MThumb", "_LThumb"));
			list.Add(text.Replace("_MThumb", "_SThumb"));
			foreach (string item in list)
			{
				SPFile file = sPWeb.GetFile(item);
				if (file.Exists)
				{
					file.Delete();
				}
			}
		}
		userProfileValueCollection.Clear();
		Commit();
	}

	internal bool UpdateFeedIdentifier(SPWeb web)
	{
		string text = MBUtilities.UserProfileFeedIdentifier(web, PartitionID);
		if (!string.IsNullOrWhiteSpace(text))
		{
			if (FeedIdentifier != text)
			{
				SetProfileFieldUnvalidatedValue("SPS-FeedIdentifier", text, setDirty: true);
				Commit(allowUnsafeUpdates: true);
			}
			return true;
		}
		return false;
	}

	internal string MakePersonalSiteUrl()
	{
		string text = (string)this["PersonalSpace"].Value;
		if (!string.IsNullOrEmpty(text) && text != "SPSSITEERROR")
		{
			string mySitePortalUrl = MakeAbsolutePersonalSiteHostUrl();
			return MakePersonalSiteUrl(mySitePortalUrl, text);
		}
		return null;
	}

	internal string MakePersonalSiteUrl(SPUrlZone urlZone)
	{
		string text = (string)this["PersonalSpace"].Value;
		if (!string.IsNullOrEmpty(text) && text != "SPSSITEERROR")
		{
			string text2 = MakeAbsolutePersonalSiteHostUrl(urlZone);
			if (string.IsNullOrEmpty(text2))
			{
				return null;
			}
			return MakePersonalSiteUrl(text2, text);
		}
		return null;
	}

	internal string MakePersonalSiteUrl(string mySitePortalUrl, string userPersonalSitePath)
	{
		if (string.IsNullOrEmpty(mySitePortalUrl))
		{
			return null;
		}
		string leftPart = new Uri(mySitePortalUrl).GetLeftPart(UriPartial.Authority);
		return Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(leftPart) + Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(userPersonalSitePath);
	}

	internal string MakeAbsolutePersonalSiteHostUrl()
	{
		return MakeAbsolutePersonalSiteHostUrl(ServerApplication.CurrentUrlZone);
	}

	internal string MakeAbsolutePersonalSiteHostUrl(SPUrlZone urlZone)
	{
		Uri remotePersonalSiteHostUrl = RemotePersonalSiteHostUrl;
		if (remotePersonalSiteHostUrl == null)
		{
			return UserProfileManager.UserProfileApplicationProxy.GetMySitePortalUrl(urlZone, UserProfileManager.PartitionID);
		}
		return remotePersonalSiteHostUrl.ToString();
	}

	public void CreatePersonalSite()
	{
		CreatePersonalSite(0);
	}

	internal void CreatePersonalSite(SPContentDatabase contentDatabase)
	{
		CreatePersonalSite(0, contentDatabase);
	}

	/// <param name="lcid">..</param>
	[ClientCallable]
	public void CreatePersonalSite(int lcid)
	{
		CreatePersonalSite(lcid, null);
	}

	private void ThrowIfNotLocalRegionPersonalSite()
	{
		if (UserProfileManager.PersonalSiteRegionalPlacement && !IsLocalRegionPersonalSite)
		{
			string text = StringResourceManager.GetString("Exception_MySite_NotLocalRegionUser");
			ULS.SendTraceTag(8439376u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "{0} User: {1}", text, AccountName);
			throw new Microsoft.Office.Server.UserProfiles.RemotePersonalSiteHostException(text);
		}
	}

	internal void CreatePersonalSite(int lcid, SPContentDatabase contentDatabase)
	{
		ThrowIfNotLocalRegionPersonalSite();
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
		{
			Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext mySiteProvisioningContext = new Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext(this);
			mySiteProvisioningContext.Lcid = lcid;
			mySiteProvisioningContext.ContentDatabase = contentDatabase;
			Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(mySiteProvisioningContext);
			mySiteInstantiationManager.CreateSite();
		}
		else
		{
			Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager2 = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(this);
			mySiteInstantiationManager2.CreateMySite(lcid, contentDatabase);
		}
	}

	[ClientCallable]
	public int CreatePersonalSiteFromWorkItem(Guid workItemType)
	{
		SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("UserProfile:CreatePersonalSiteFromWorkItem", 5330658u, 5330689u, 5330690u, AccountName, default(Guid));
		ULS.SendTraceTag(7463372u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UserProfile:CreatePersonalSiteFromWorkItem: My site sync provisioning request for User:'{0}'. WorkItemType = [{1}]", AccountName, workItemType);
		try
		{
			ThrowIfNotLocalRegionPersonalSite();
			Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState state = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(ID, delegate
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2))
				{
					Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(this);
					state = mySiteInstantiationManager.DequeueAndCreateSite(workItemType);
				}
				else
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningManager.CreatePersonalSite(this, workItemType, out state);
					});
				}
			});
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2))
			{
				LogSyncProvState(sPReliabilityMonitor, state);
			}
			else
			{
				ULS.SendTraceTag(7463373u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Successfully created the personal site for: '{0}', site creation attempt: [{1}].", AccountName, PersonalSiteNumberOfRetries);
				sPReliabilityMonitor.Success();
			}
			return (int)state;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6158099u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "CreatePersonalSiteFromWorkItem: Error creating personal site. user: [{0}], Id=[{1}], workItemType [{2}], Error: {3}", AccountName, ID, workItemType, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		finally
		{
			sPReliabilityMonitor.Dispose();
		}
	}

	private void LogSyncProvState(SPReliabilityMonitor monitor, Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState state)
	{
		switch (state)
		{
		case Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Created:
			ULS.SendTraceTag(7463374u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UserProfile:CreatePersonalSiteFromWorkItem: Successfully created the personal site for: '{0}', site creation attempt: [{1}].", AccountName, PersonalSiteNumberOfRetries);
			monitor.Success();
			break;
		case Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating:
			ULS.SendTraceTag(7463375u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UserProfile:CreatePersonalSiteFromWorkItem: Personal site already creating for: '{0}', site creation attempt: [{1}].", AccountName, PersonalSiteNumberOfRetries);
			monitor.Success();
			break;
		case Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException:
			ULS.SendTraceTag(7463376u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "UserProfile:CreatePersonalSiteFromWorkItem: Nonretryable exception thrown when creating personal site for: '{0}', site creation attempt: [{1}].", AccountName, PersonalSiteNumberOfRetries);
			monitor.UnexpectedFailure("UserProfile:CreatePersonalSiteFromWorkItem: Nonretryable exception thrown when creating personal site");
			break;
		default:
			ULS.SendTraceTag(7463377u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "UserProfile:CreatePersonalSiteFromWorkItem: Not creating personal site for: '{0}', due to '{2}', site creation attempt: [{1}].", AccountName, PersonalSiteNumberOfRetries, state.ToString());
			monitor.ExpectedFailure(0u, "UserProfile:CreatePersonalSiteFromWorkItem: Not creating personal site");
			break;
		}
	}

	[ClientCallable]
	public void CreatePersonalSiteEnque(bool isInteractive)
	{
		CreatePersonalSiteEnque(isInteractive, out var _);
	}

	[ClientCallable]
	public static int CreatePersonalSiteSyncFromWorkItem(Guid workItemType)
	{
		UserProfile userProfile = null;
		try
		{
			userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			return userProfile.CreatePersonalSiteFromWorkItem(workItemType);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6158100u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "CreatePersonalSiteSyncFromWorkItem: Error creating personal site. user: [{0}], Id=[{1}], workItemType [{2}], Error: {3}", (userProfile != null) ? userProfile.AccountName : "", userProfile?.ID ?? Guid.Empty, workItemType, ex.ToString());
			throw;
		}
	}

	internal void CreatePersonalSiteEnque(bool isInteractive, out Guid workItemType)
	{
		ThrowIfNotLocalRegionPersonalSite();
		try
		{
			Guid wiType = Guid.Empty;
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(ID, delegate
			{
				Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(this);
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
				{
					mySiteInstantiationManager.EnqueueWorkItem(isInteractive, out wiType);
				}
				else
				{
					mySiteInstantiationManager.CreateMySiteEnqueue(isInteractive, out wiType);
				}
			});
			workItemType = wiType;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6158101u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "CreatePersonalSiteEnque(2): Error enqueing user: [{0}], Id:[{1}], IsInteractive: [{2}], Error: {3}", AccountName, ID, isInteractive, ex.ToString());
			throw;
		}
	}

	internal static void AssociatePersonalSiteUrlAndActivateMySiteCapabilities(SPSite provisionedSite, UserProfile userprofile)
	{
		if (provisionedSite == null)
		{
			throw new ArgumentNullException("provisionedSite");
		}
		if (userprofile == null)
		{
			throw new ArgumentNullException("userprofile");
		}
		SPUser owner = provisionedSite.Owner;
		if (owner == null)
		{
			throw new ArgumentException("MySite owner cannot be null");
		}
		string strError = string.Empty;
		string loginName = owner.LoginName;
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.PersonalSiteInstantiationContext personalSiteInstantiationContext = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.InitPersonalSiteInstantiationContext(userprofile);
		try
		{
			if (personalSiteInstantiationContext.CanUseStorage)
			{
				provisionedSite.Features.Add(new Guid("0EE1129F-A2F3-41A9-9E9C-C7EE619A8C33"), force: true);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2102989u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "AssociatePersonalSiteUrlAndActivateMySiteCapabilities: Failed activating requested features ({0}, {1}): {2}.", loginName, provisionedSite.Url, ex.Message);
			throw;
		}
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = userprofile.UserProfileManager.UserProfileApplicationProxy.GetPersonalSiteConfiguration(userprofile.PartitionID);
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.PostSelfServiceCreateSite(userprofile, provisionedSite, ref strError, personalSiteConfiguration);
		userprofile["PersonalSpace"].SetUnvalidatedValue(provisionedSite.ServerRelativeUrl);
		userprofile.Commit();
		if (!string.IsNullOrEmpty(strError))
		{
			Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.UpdateMySiteCreationMonitoringData(userprofile, strError + " - PersonalSitePartialCreateException", PersonalSiteInstantiationState.ErrorPartialCreate);
			ULS.SendTraceTag(2102990u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Personal site was created, but some settings were not applied ({0}, {1}): {2}.", loginName, provisionedSite.ServerRelativeUrl, strError);
			throw new PersonalSitePartialCreateException(strError);
		}
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.UpdateMySiteCreationMonitoringData(userprofile, string.Empty, PersonalSiteInstantiationState.Created);
		ULS.SendTraceTag(2102991u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Personal site successfully created for user: ({0}) at ({1}).", loginName, provisionedSite.ServerRelativeUrl);
	}

	internal void OnPersonalSiteDeleting()
	{
		try
		{
			ULS.SendTraceTag(2418631u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Verbose, "Entering OnPersonalSiteDeleting for user {0}.", this["AccountName"].Value);
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SetProfileFieldUnvalidatedValue("SPS-PersonalSiteInstantiationState", PersonalSiteInstantiationState.Deleted, setDirty: true);
				string[] array = new string[3] { "PersonalSpace", "SPS-FeedIdentifier", "SPS-PersonalSiteCapabilities" };
				string[] array2 = array;
				foreach (string strPropName in array2)
				{
					UserProfileValueCollection userProfileValueCollection = this[strPropName];
					userProfileValueCollection.ClearUnvalidated();
					userProfileValueCollection.IsDirty = true;
				}
				Commit();
			});
			ULS.SendTraceTag(2418632u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "OnPersonalSiteDeleting for user {0}: Successfully cleared the PersonalSiteUrl.", this["AccountName"].Value);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2418633u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex, "OnPersonalSiteDeleting failed for user {0}.", this["AccountName"].Value);
		}
	}

	internal void DeletePersonalSite()
	{
		if (m_objManager.IsProfileAdmin)
		{
			if (PersonalUrl != null)
			{
				if (SPSite.Exists(new Uri(PersonalUrl.AbsoluteUri), checkContentDb: true))
				{
					ULS.SendTraceTag(1905420u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Deleting personal site: {0}", PersonalUrl);
					PersonalSite.Delete(deleteADAccounts: false, gradualDelete: false);
				}
				UserProfileValueCollection userProfileValueCollection = this["PersonalSpace"];
				if (userProfileValueCollection.Count > 0)
				{
					userProfileValueCollection.ClearUnvalidated();
					Commit();
				}
			}
			return;
		}
		ULS.SendTraceTag(1905421u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Must be farm admin to call DeletePersonalSite");
		throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_MemberGlobal_cs5"));
	}

	internal static string GetMySiteDocumentLibraryFullUrl(UserProfile userProfile, bool defaultView = true)
	{
		string result = string.Empty;
		SPSite personalSite = userProfile.PersonalSite;
		if (personalSite != null)
		{
			SPWeb rootWeb = userProfile.PersonalSite.RootWeb;
			if (rootWeb != null && personalSite.CompatibilityLevel >= 15)
			{
				result = ((!defaultView) ? personalSite.MakeFullUrl("Documents") : personalSite.MakeFullUrl("Documents/Forms/All.aspx"));
			}
		}
		return result;
	}

	internal string GetPersonalSiteOptimisticRelativeUrl(bool bCollision)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
		{
			return Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetDesiredRelativeUrl(this);
		}
		return Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.CreateMySiteUrl(this, bCollision ? Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username : Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username);
	}

	internal string GenerateFileName(bool bCollision)
	{
		string strAccountName = (string)this["AccountName"].Value;
		string strUserName = (string)this["UserName"].Value;
		return GenerateFileName(bCollision, strAccountName, strUserName, UserProfileManager);
	}

	internal static string GenerateFileName(bool bCollision, string strAccountName, string strUserName, UserProfileManager upm)
	{
		string empty = string.Empty;
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = upm.UserProfileApplicationProxy.GetPersonalSiteConfiguration(upm.PartitionID);
		if (string.IsNullOrEmpty(strUserName))
		{
			strUserName = GetUserName(strAccountName);
		}
		empty = ((personalSiteConfiguration.PersonalSiteFormat != SiteNameFormat.Domain_Username && (!bCollision || personalSiteConfiguration.PersonalSiteFormat != SiteNameFormat.Username_CollisionDomain) && !strUserName.StartsWith("_", StringComparison.Ordinal)) ? strUserName : ((!SPClaimProviderManager.IsEncodedClaim(strAccountName)) ? strAccountName : (GetProviderName(strAccountName) + "_" + GetUserName(strAccountName))));
		return NormalizeSiteName(empty);
	}

	private static string NormalizeSiteName(string strSiteName)
	{
		char[] array = new char[15]
		{
			'\\', '@', '.', '"', '#', '%', '&', '*', ':', '<',
			'>', '?', '{', '|', '}'
		};
		strSiteName = strSiteName.ToLower(CultureInfo.InvariantCulture);
		char[] array2 = array;
		foreach (char oldChar in array2)
		{
			strSiteName = strSiteName.Replace(oldChar, '_');
		}
		if (strSiteName.StartsWith("_", StringComparison.Ordinal))
		{
			ULS.SendTraceTag(1869051505u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreatePersonalSite: The site name begins with the reserved character '_', which has been silently removed.");
			strSiteName = strSiteName.TrimStart('_');
		}
		return strSiteName;
	}

	/// <summary>Commits changes made to the user profile to the user profile database.</summary>
	public sealed override void Commit()
	{
		Commit(allowUnsafeUpdates: false);
	}

	internal void Commit(bool allowUnsafeUpdates)
	{
		uint startTag = TaggingUtilities.ReserveTag(5592926u);
		uint successTag = TaggingUtilities.ReserveTag(5592927u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592928u);
		string scenarioName = "EditUserProfile_Commit";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
		if (!HasFullAccessRights && !CheckEditPermission(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(m_objManager)) && !m_objManager.IsAppProfileAdmin)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5592929u), "EditUserProfile_Commit Unauthorizedaccess");
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs27"));
		}
		bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.FederatedDirectoryRichDirectoryUpdateCacheOnProfileOMUpdate, PartitionID);
		bool bBypassCanary;
		if (allowUnsafeUpdates)
		{
			bBypassCanary = true;
		}
		else
		{
			bool flag2 = (m_RecordId == 0 || creationType != CreationType.ExistingUser) && IsUserSelf();
			bBypassCanary = flag2;
		}
		using (new SPMonitoredScope("UserProfile.Commit() for '" + AccountName + "'"))
		{
			UserProfileValueCollection[] modifiedProperties = null;
			if (flag)
			{
				modifiedProperties = m_UserProfileFields.Values.Where((UserProfileValueCollection upvc) => upvc.IsDirty).ToArray();
			}
			if (m_Guid == Guid.Empty)
			{
				GetOrCreateProfile();
			}
			UpdateBlobProfile(bBypassCanary);
			Microsoft.Office.Server.UserProfiles.UserProfileUpdateWrapper userProfileUpdateWrapper = new Microsoft.Office.Server.UserProfiles.UserProfileUpdateWrapper(m_Guid, AccountName, (byte)creationType, base.ProfileSubtype.Name);
			bool flag3 = false;
			string text = "";
			string text2 = "Starting to iterate over properties";
			try
			{
				foreach (UserProfileValueCollection value in m_UserProfileFields.Values)
				{
					if (!value.IsDirty)
					{
						continue;
					}
					text2 = "Getting Next Property";
					ProfileSubtypeProperty profileSubtypeProperty = value.ProfileSubtypeProperty;
					text = profileSubtypeProperty.Name;
					text2 = "Next Property is " + profileSubtypeProperty.Name;
					if (!profileSubtypeProperty.IsSection)
					{
						text2 = "Getting Property DataType";
						PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[profileSubtypeProperty.CoreProperty.Type];
						text2 = "Got Property DataType";
						if (propertyDataType.StorageType == PropertyDataType.StorageTypes.Simple && propertyDataType.SqlType != "varbinary")
						{
							text2 = "Adding Property to update collection";
							userProfileUpdateWrapper.AddProperty(value, value.Privacy);
							flag3 = true;
							text2 = "Added Property to update collection";
						}
					}
				}
			}
			catch (Exception ex)
			{
				CleanUpdateProfileException(bBypassCanary: true);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592930u), ex);
				ULS.SendTraceTag(2402140u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.Commit failed with the following reason: {0} while computing Property {1} for Account {2} at Checkpoint {3} ", ex, text, AccountName, text2);
				throw new InvalidValueException(StringResourceManager.GetString("Exception_UserProfile_cs29"));
			}
			if (flag3)
			{
				UpdateProfile(userProfileUpdateWrapper, bBypassCanary);
			}
			if (!IsUserSelf())
			{
				string accountName = AccountName;
				string strCurrentAccountName = m_objManager.strCurrentAccountName;
				ULS.SendTraceTag(1869051506u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, string.Format(CultureInfo.InstalledUICulture, StringResourceManager.GetString("Event_Message_ProfileUpdatedByOthers"), new object[2] { accountName, strCurrentAccountName }));
			}
			foreach (UserProfileValueCollection value2 in m_UserProfileFields.Values)
			{
				value2.IsDirty = false;
			}
			creationType = CreationType.ExistingUser;
			if (flag && modifiedProperties.Length > 0)
			{
				Guid correlationId = ULS.CorrelationGetVisibleID();
				Task.Factory.StartNew(delegate
				{
					try
					{
						ULS.CorrelationCloseExistingAndStartNew(correlationId);
						NotifyDirectoryOfProfileUpdate(modifiedProperties);
					}
					finally
					{
						ULS.CorrelationEnd();
					}
				});
			}
		}
		sPReliabilityMonitor.Success();
	}

	private void NotifyDirectoryOfProfileUpdate(UserProfileValueCollection[] modifiedProperties)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionId", PartitionID);
		dictionary.Add("RecordId", base.RecordId);
		Dictionary<string, object> dictionary2 = dictionary;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("NotifyDirectoryOfProfileUpdate", TaggingUtilities.ReserveTag(8704161u), TaggingUtilities.ReserveTag(8704162u), TaggingUtilities.ReserveTag(8704163u), SPLogType.Engagement, dictionary2);
		try
		{
			bool flag = false;
			foreach (UserProfileValueCollection userProfileValueCollection in modifiedProperties)
			{
				if (Microsoft.Office.Server.UserProfiles.SharedSPDirectoryInternals.UpaPropertyIdToSharePointProviderPropertyNameMap.ContainsKey(userProfileValueCollection.ProfileSubtypeProperty.PropertyID))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(8704192u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.NotifyDirectoryOfProfileUpdate: no SharePointDirectoryAdapter-mastered attributes were modified.");
				sPReliabilityMonitor.Success(dictionary2);
				return;
			}
			SPServiceContext context = SPServiceContext.GetContext(ProfileManager.UserProfileApplicationProxy.ServiceApplicationProxyGroup, new SPSiteSubscriptionIdentifier(PartitionID));
			using (new SPServiceContextScope(context))
			{
				DirectorySession ds = new DirectorySession(DirectorySessionOptions.SynchronousNotifyOperation);
				if (!TryGetDirectoryUser(ds, out var fdirUser))
				{
					ULS.SendTraceTag(8704193u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.NotifyDirectoryOfProfileUpdate: failed to get user, cannot continue.");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704194u), "Failed to get user", dictionary2);
					return;
				}
				dictionary2.Add("UserObjectId", fdirUser.Id);
				AdapterManager currentAdapterManager = Microsoft.Office.Server.UserProfiles.SharedSPDirectoryInternals.CurrentAdapterManager;
				if (currentAdapterManager == null)
				{
					ULS.SendTraceTag(8704195u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.NotifyDirectoryOfProfileUpdate: CurrentAdapterManager is null, cannot continue.");
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8704196u), "CurrentAdapterManager is null", dictionary2);
					return;
				}
				UserRequestSchema userRequestSchema = new UserRequestSchema();
				try
				{
					FillChangedDirectorySchema(modifiedProperties, userRequestSchema, fdirUser);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8704197u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.NotifyDirectoryOfProfileUpdate: Failure during changed schema construction, will not update cache. Exception: {0}.", ex);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704198u), ex, dictionary2);
					return;
				}
				try
				{
					currentAdapterManager.NotifyChanges(fdirUser, userRequestSchema);
					sPReliabilityMonitor.Success();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(8704199u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.NotifyDirectoryOfProfileUpdate: Failure while notifying AdapterManager: {0}.", ex2);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704200u), ex2, dictionary2);
				}
			}
		}
		catch (Exception ex3)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704201u), ex3, dictionary2);
		}
	}

	private static void FillChangedDirectorySchema(UserProfileValueCollection[] modifiedProperties, UserRequestSchema changedSchema, Microsoft.Office.Server.Directory.User fdirUser)
	{
		ICollection<PropertyType> propertyDefinitions = SharePointDirectorySchema.PropertyDefinitions;
		ICollection<ResourceType> resourceDefinitions = SharePointDirectorySchema.ResourceDefinitions;
		ICollection<LinkType> linkDefinitions = SharePointDirectorySchema.LinkDefinitions;
		string fdirPropertyName = null;
		Func<Microsoft.Office.Server.Directory.SchemaType, bool> predicate = (Microsoft.Office.Server.Directory.SchemaType st) => string.Equals(st.Name, fdirPropertyName, StringComparison.OrdinalIgnoreCase);
		foreach (UserProfileValueCollection userProfileValueCollection in modifiedProperties)
		{
			if (!Microsoft.Office.Server.UserProfiles.SharedSPDirectoryInternals.UpaPropertyIdToSharePointProviderPropertyNameMap.TryGetValue(userProfileValueCollection.ProfileSubtypeProperty.PropertyID, out fdirPropertyName))
			{
				continue;
			}
			ULS.SendTraceTag(8704202u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.FillChangedDirectorySchema: will update cached values for Federated Directory property '{0}'.", fdirPropertyName);
			CoreProperty coreProperty = userProfileValueCollection.ProfileSubtypeProperty.CoreProperty;
			if (propertyDefinitions.Any(predicate))
			{
				changedSchema.Properties.Add(fdirPropertyName);
				IProperty property = fdirUser.GetProperty(fdirPropertyName);
				if (property.IsMultiValued)
				{
					ULS.SendTraceTag(8704203u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered MultiValue property '{0}' was modified via Profile OM.", fdirPropertyName);
					Microsoft.Office.Server.Directory.PropertyCollection propertyCollection = (Microsoft.Office.Server.Directory.PropertyCollection)property;
					Guid typeId = property.TypeId;
					List<Microsoft.Office.Server.Directory.Property> list = new List<Microsoft.Office.Server.Directory.Property>(userProfileValueCollection.Count);
					Term[] taxonomyTerms = userProfileValueCollection.GetTaxonomyTerms();
					if (taxonomyTerms != null)
					{
						foreach (Term term in taxonomyTerms)
						{
							string termStringForTermId = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetTermStringForTermId(coreProperty, term.Id);
							list.Add(new Microsoft.Office.Server.Directory.Property(typeId, term.Id, termStringForTermId));
						}
					}
					propertyCollection.ReplaceAllAttributes(list);
				}
				else
				{
					ULS.SendTraceTag(8704204u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered property '{0}' was modified via Profile OM.", fdirPropertyName);
					property.SetValue(userProfileValueCollection.Value);
				}
			}
			else if (resourceDefinitions.Any(predicate))
			{
				changedSchema.Resources.Add(fdirPropertyName);
				IResource resource = fdirUser.GetResource(fdirPropertyName);
				if (resource.IsMultiValued)
				{
					ULS.SendTraceTag(8704205u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered MultiValue resource '{0}' was modified via Profile OM. This is unexpected and the modified value will NOT be cached in Federated Directory.", fdirPropertyName);
				}
				else
				{
					ULS.SendTraceTag(8704206u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered resource '{0}' was modified via Profile OM.", fdirPropertyName);
					resource.SetValue(userProfileValueCollection.Value);
				}
			}
			else if (linkDefinitions.Any(predicate))
			{
				ULS.SendTraceTag(8704207u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered Link '{0}' was modified via Profile OM. This is unexpected and the modified value will NOT be cached in Federated Directory.", fdirPropertyName);
			}
			else
			{
				ULS.SendTraceTag(8704208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.FillChangedDirectorySchema: SharePointDirectoryAdapter-mastered attribute '{0}' that is not a Property, Resource, or Link was modified via Profile OM. This is unexpected and the modified value will NOT be cached in Federated Directory.", fdirPropertyName);
			}
		}
	}

	private bool TryGetDirectoryUser(DirectorySession ds, out Microsoft.Office.Server.Directory.User fdirUser)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TryGetDirectoryUser", TaggingUtilities.ReserveTag(8704209u), TaggingUtilities.ReserveTag(8704210u), TaggingUtilities.ReserveTag(8704211u), SPLogType.Engagement, dictionary);
		UserRequestSchema userRequestSchema = new UserRequestSchema();
		userRequestSchema.Properties.Add(Microsoft.Office.Server.Directory.User.BuiltInSchema.Properties.Id);
		UserRequestSchema requestSchema = userRequestSchema;
		Guid? guid = this["msOnline-ObjectId"].Value as Guid?;
		if (guid.HasValue)
		{
			RequestStatus requestStatus = ds.TryGetUser(guid.Value, requestSchema, out fdirUser);
			if (fdirUser == null || requestStatus.RequestStatusType != RequestStatusType.Success)
			{
				AggregateException ex = new AggregateException(requestStatus.RequestFailures.Select((RequestFailure f) => f.Failure));
				ULS.SendTraceTag(8704212u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.TryGetDirectoryUser: failed to get user from Federated Directory by id: {0}.", ex);
				dictionary.Add("TryGetUserFailures", ex);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704213u), "Failed to get user by id", dictionary);
				return false;
			}
		}
		else
		{
			ULS.SendTraceTag(8704214u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.TryGetDirectoryUser: no MSOnlineObjectId in profile db for user '{0}', will lookup user in Federated Directory by PrincipalName.", AccountName);
			IEnumerable<Microsoft.Office.Server.Directory.User> users;
			RequestStatus requestStatus = ds.TryGetUsers(Microsoft.Office.Server.Directory.User.BuiltInSchema.Properties.PrincipalName, new string[1] { AccountName }, requestSchema, out users);
			if (requestStatus.RequestStatusType != RequestStatusType.Success || users == null)
			{
				AggregateException ex2 = new AggregateException(requestStatus.RequestFailures.Select((RequestFailure f) => f.Failure));
				ULS.SendTraceTag(8704215u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.TryGetDirectoryUser: failed to get user object by UPN: {0}", ex2);
				dictionary.Add("TryGetUsersByPrincipalNameFailures", ex2);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704216u), "Failed to get user by principal name", dictionary);
				fdirUser = null;
				return false;
			}
			Microsoft.Office.Server.Directory.User[] array = users.ToArray();
			if (array.Length != 1)
			{
				Guid[] array2 = array.Select((Microsoft.Office.Server.Directory.User u) => u.Id).ToArray();
				ULS.SendTraceTag(8704217u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.TryGetDirectoryUser: more than one user found matching the user's PrincipalName: {0}", string.Join(", ", array2));
				dictionary.Add("MatchingUserIdsByPrincipalName", array2);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8704218u), "More than one user found matching the user's PrincipalName", dictionary);
				fdirUser = null;
				return false;
			}
			fdirUser = array[0];
		}
		ULS.SendTraceTag(8704219u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.TryGetDirectoryUser: got user (Id='{0}')", fdirUser.Id);
		dictionary.Add("UserObjectId", fdirUser.Id);
		sPReliabilityMonitor.Success(dictionary);
		return true;
	}

	/// <summary>Gets an enumerator for the properties of a user profile such as property name or property value pairs.</summary>
	/// <returns>An enumerator for the properties of a user profile.</returns>
	public IDictionaryEnumerator GetEnumerator()
	{
		return m_UserProfileFields.GetEnumerator();
	}

	public UserProfile GetCommonManager()
	{
		LoadManagersFromHierarchyCache();
		LoadCommonManagerFromHierarchyCache();
		if (m_CommonManager == null && m_CachedCommonManagerID.HasValue)
		{
			if (m_CachedManagers != null)
			{
				UserProfile[] cachedManagers = m_CachedManagers;
				foreach (UserProfile userProfile in cachedManagers)
				{
					if (userProfile.RecordId == m_CachedCommonManagerID)
					{
						m_CommonManager = userProfile;
						break;
					}
				}
			}
			else
			{
				m_CommonManager = m_objManager.GetUserProfile(m_CachedCommonManagerID.Value, doNotResolveToMasterAccount: false, loadFullProfile: true);
			}
		}
		return m_CommonManager;
	}

	public UserProfile[] GetManagers()
	{
		if (!m_bManagersInited)
		{
			RefreshManagers();
		}
		return m_Managers;
	}

	internal UserProfile[] GetManagersFromCache()
	{
		LoadManagersFromHierarchyCache();
		if (m_CachedManagers == null)
		{
			long lFailedCount = 0L;
			List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objManager, m_CachedManagerIDs, includeNullsForUnresolvableUsers: false, ref lFailedCount);
			m_CachedManagers = bulkUserProfiles.ToArray();
		}
		return m_CachedManagers;
	}

	internal List<long> GetManagerRecordIDsFromCache()
	{
		LoadManagersFromHierarchyCache();
		return m_CachedManagerIDs;
	}

	private void LoadManagersFromHierarchyCache()
	{
		if (!m_bManagersCached)
		{
			Microsoft.Office.Server.UserProfiles.ProfileMasterCache profileMasterCache = Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(SPServiceContext.Current);
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForUser = profileMasterCache.GetProfileTreeNodeForUser(RecordId);
			for (IHierarchyData parent = profileTreeNodeForUser.GetParent(); parent != null; parent = parent.GetParent())
			{
				Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)parent.Item;
				m_CachedManagerIDs.Add(profileTreeNodeBase.RecordId);
			}
			m_CachedManagerIDs.Reverse();
			m_bManagersCached = true;
		}
	}

	private void LoadCommonManagerFromHierarchyCache()
	{
		if (m_bCommonManagerCached)
		{
			return;
		}
		LoadManagersFromHierarchyCache();
		long userProfileRecordId = ProfileLoader.GetProfileLoader().GetUserProfileRecordId();
		Microsoft.Office.Server.UserProfiles.ProfileMasterCache profileMasterCache = Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(SPServiceContext.Current);
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForUser = profileMasterCache.GetProfileTreeNodeForUser(userProfileRecordId);
		for (IHierarchyData parent = profileTreeNodeForUser.GetParent(); parent != null; parent = parent.GetParent())
		{
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)parent.Item;
			if (m_CachedManagerIDs.Contains(profileTreeNodeBase.RecordId))
			{
				m_CachedCommonManagerID = profileTreeNodeBase.RecordId;
				break;
			}
		}
		m_bCommonManagerCached = true;
	}

	public void RefreshManagers()
	{
		long userProfileRecordId = ProfileLoader.GetProfileLoader(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID).GetUserProfileRecordId();
		using (new SPMonitoredScope("UserProfile.RetrieveCommonManager", TraceSeverity.Medium))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetCommonManager");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@MyRecordId", SqlDbType.BigInt).Value = m_RecordId;
			sqlCommand.Parameters.Add("@YourRecordId", SqlDbType.BigInt).Value = userProfileRecordId;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			try
			{
				ArrayList arrayList = new ArrayList();
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					while (sqlDataReader.Read())
					{
						Guid guid = (Guid)sqlDataReader["UserID"];
						long recordId = (long)sqlDataReader["RecordId"];
						string safeString = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["NTName"]);
						string safeString2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["PreferredName"]);
						string safeString3 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Email"]);
						string safeString4 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["SipAddress"]);
						string safeString5 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["Title"]);
						int profileSubtypeId = (int)sqlDataReader["ProfileSubtypeID"];
						string safeString6 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(sqlDataReader["PictureUrl"]);
						UserProfile userProfile = new UserProfile(m_objManager, safeString, safeString2, safeString3, safeString4, guid, recordId, profileSubtypeId, safeString6, safeString5, null);
						if (Convert.ToBoolean(sqlDataReader["FirstCommon"], CultureInfo.InvariantCulture))
						{
							m_CommonManager = userProfile;
						}
						arrayList.Add(userProfile);
					}
				}
				m_Managers = (UserProfile[])arrayList.ToArray(typeof(UserProfile));
				if (sqlParameter.Value != DBNull.Value && sqlParameter.Value != null)
				{
					int num = (int)sqlParameter.Value;
					if ((num & 1) > 0)
					{
						ULS.SendTraceTag(1869051508u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Encountered loop when following the manager chain for user with ID: {0}.", m_Guid.ToString());
					}
					if ((num & 2) > 0)
					{
						ULS.SendTraceTag(1869051509u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "The manager chain exceeded the maximum length when calculating the common manager between two users: '{0}' and '{1}'.", m_RecordId, userProfileRecordId);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869051507u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.RefreshManagers() Exception (UserId = '{0}'): {1}", m_Guid, ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
		}
		m_bManagersInited = true;
	}

	/// <summary>Returns an array of organization profiles representing organizations to which this user directly belongs.</summary>
	/// <param name="fRefresh">A value indicating whether the array of organization profiles should be updated. If this list of organization profiles has already been initialized, it might not be thoroughly up-to-date unless it is refreshed.</param>
	[Obsolete("This method is no longer supported.")]
	public OrganizationProfile[] GetMyOrganizations(bool fRefresh)
	{
		if (fRefresh)
		{
			RefreshMyOrganizations();
		}
		if (m_myOrganizations != null && m_myOrganizations.Length > 0)
		{
			return m_myOrganizations;
		}
		return null;
	}

	/// <summary>Returns an array of organization profiles representing organizations to which this user directly belongs.</summary>
	[Obsolete("This method is no longer supported.")]
	public OrganizationProfile[] GetMyOrganizations()
	{
		if (!m_bMyOrganizationsInited)
		{
			RefreshMyOrganizations();
		}
		if (m_bMyOrganizationsInited && m_myOrganizations != null && m_myOrganizations.Length > 0)
		{
			return m_myOrganizations;
		}
		return null;
	}

	/// <summary>Returns an array of organization profiles, including child organizations. </summary>
	[Obsolete("This method is no longer supported.")]
	public OrganizationProfile[] GetMyOrganizationChains()
	{
		if (!m_bMyOrganizationsInited)
		{
			RefreshMyOrganizations();
		}
		if (m_bMyOrganizationsInited && m_myOrganizationChains != null && m_myOrganizationChains.Length > 0)
		{
			return m_myOrganizationChains;
		}
		return null;
	}

	/// <summary>Returns an array of organization profiles representing organizations that report to this user.</summary>
	[Obsolete("This method is no longer supported.")]
	public OrganizationProfile[] GetMyDirectReportOrganizations()
	{
		if (!m_bMyOrganizationsInited)
		{
			RefreshMyOrganizations();
		}
		if (m_bMyOrganizationsInited && m_myOrganizationsDirect != null && m_myOrganizationsDirect.Length > 0)
		{
			return m_myOrganizationsDirect;
		}
		return null;
	}

	[Obsolete("This method is no longer supported.")]
	private void RefreshMyOrganizations()
	{
		using (new SPMonitoredScope("UserProfile.RetrieveMyOrganizations", TraceSeverity.Medium))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetOrganizationMembershipForUser");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = this["AccountName"].Value;
			try
			{
				OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID);
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					List<OrganizationProfile> list = new List<OrganizationProfile>();
					while (sqlDataReader.Read())
					{
						OrganizationProfile item = (OrganizationProfile)organizationProfileManager.GetSafeProfile(sqlDataReader);
						list.Add(item);
					}
					m_myOrganizations = list.ToArray();
				}
				if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
				{
					List<OrganizationProfile> list2 = new List<OrganizationProfile>();
					while (sqlDataReader.Read())
					{
						OrganizationProfile item2 = (OrganizationProfile)organizationProfileManager.GetSafeProfile(sqlDataReader);
						list2.Add(item2);
					}
					m_myOrganizationChains = list2.ToArray();
				}
				if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
				{
					List<OrganizationProfile> list3 = new List<OrganizationProfile>();
					while (sqlDataReader.Read())
					{
						OrganizationProfile item3 = (OrganizationProfile)organizationProfileManager.GetSafeProfile(sqlDataReader);
						list3.Add(item3);
					}
					m_myOrganizationsDirect = list3.ToArray();
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(2020631402u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.RefreshMyOrganizations() Exception (UserId = '{0}'): {1}", m_Guid, ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
		}
		m_bMyOrganizationsInited = true;
	}

	/// <summary>Returns all changes made to this user's data</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeCollection" />
	/// </returns>
	public override UserProfileChangeCollection GetChanges()
	{
		UserProfileChangeQuery changeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		return GetChanges(changeQuery);
	}

	/// <summary>Returns all changes made to this user's data since a given time specified by the change token.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeCollection" />
	/// </returns>
	/// <param name="changeToken">A change token representing a point in time in the change history.</param>
	public override UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken)
	{
		if (changeToken == null)
		{
			throw new ArgumentNullException("changeToken");
		}
		UserProfileChangeQuery userProfileChangeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		userProfileChangeQuery.ChangeTokenStart = changeToken;
		return GetChanges(userProfileChangeQuery);
	}

	/// <summary>Returns changes to this user’s data that are defined by the specified change query.</summary>
	/// <param name="changeQuery">A query representing the requested types of changes, types of objects, and change token.</param>
	public override UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery)
	{
		if (changeQuery == null)
		{
			throw new ArgumentNullException("changeQuery");
		}
		if (!(changeQuery is UserProfileChangeQuery))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileChanges_cs2"), new object[2] { "changeQuery", "UserProfileChangeQuery" }));
		}
		return ProfileBase.GetChanges(m_objManager, base.ViewerRights, changeQuery, restrictToColleagueChanges: false, fSortDescending: false, this);
	}

	internal UserProfileChangeCollection GetChanges(UserProfileChangeQuery changeQuery, bool restrictToColleagueChanges, bool fSortDescending)
	{
		if (changeQuery == null)
		{
			throw new ArgumentNullException("changeQuery");
		}
		return ProfileBase.GetChanges(m_objManager, base.ViewerRights, changeQuery, restrictToColleagueChanges, fSortDescending, this);
	}

	/// <summary>Returns all changes made to this user's colleagues' data.</summary>
	[Obsolete("This has been replaced by GetColleagueChangesByDate", false)]
	public UserProfileChangeDictionary GetColleagueChanges()
	{
		UserProfileChangeQuery changeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		return GetColleagueChanges(changeQuery);
	}

	/// <summary>Returns all changes made to this user's colleagues' data since a given time specified by the change token.</summary>
	/// <param name="changeToken">A change token representing a point in time in the change history.</param>
	[Obsolete("This has been replaced by GetColleagueChangesByDate", false)]
	public UserProfileChangeDictionary GetColleagueChanges(UserProfileChangeToken changeToken)
	{
		UserProfileChangeQuery userProfileChangeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		userProfileChangeQuery.ChangeTokenStart = changeToken;
		return GetColleagueChanges(userProfileChangeQuery);
	}

	/// <summary>Returns all changes made to this user's colleagues' data that are defined by the specified change query.</summary>
	/// <param name="changeQuery">A query representing the requested types of changes, types of objects, and change token.</param>
	[Obsolete("This has been replaced by GetColleagueChangesByDate", false)]
	public UserProfileChangeDictionary GetColleagueChanges(UserProfileChangeQuery changeQuery)
	{
		if (!HasFullAccessRights)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs30"));
		}
		if (changeQuery == null || changeQuery.ChangeTokenStart == null)
		{
			throw new ArgumentNullException("changeQuery");
		}
		using (new SPMonitoredScope("UserProfile.RetrieveColleagueEvents", TraceSeverity.Medium))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetUserColleagueEvents");
			sqlCommand.CommandTimeout = 180;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
			sqlCommand.Parameters.Add("@MinEventTime", SqlDbType.DateTime).Value = changeQuery.ChangeTokenStart.ChangeTime;
			sqlCommand.Parameters.Add("@ChangeTypeMask", SqlDbType.Int).Value = changeQuery.m_changeTypeMask;
			sqlCommand.Parameters.Add("@ObjectTypeMask", SqlDbType.Int).Value = changeQuery.m_objectTypeMask;
			try
			{
				UserProfileChangeDictionary userProfileChangeDictionary = new UserProfileChangeDictionary();
				UserProfileChangeCollection userProfileChangeCollection = new UserProfileChangeCollection(null, isCountLimited: true);
				Microsoft.Office.Server.UserProfiles.SiteACLValidator<ChangeForUser> siteACLValidator = null;
				List<ChangeForUser> list = new List<ChangeForUser>();
				long num = -1L;
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					while (sqlDataReader.Read())
					{
						ProfileBaseChange oneChange = ProfileBase.GetOneChange(m_objManager, sqlDataReader, restrictToColleagueProperties: true, loadProfile: false, null);
						if (oneChange == null)
						{
							continue;
						}
						if (oneChange.RecordId != num)
						{
							if (userProfileChangeCollection != null && num != -1)
							{
								userProfileChangeDictionary.Add(num, userProfileChangeCollection);
							}
							num = oneChange.RecordId;
							userProfileChangeCollection = new UserProfileChangeCollection(changeQuery.ChangeTokenStart, isCountLimited: true);
						}
						if (oneChange is UserProfileSiteMembershipChange userProfileSiteMembershipChange)
						{
							if (siteACLValidator == null)
							{
								siteACLValidator = new Microsoft.Office.Server.UserProfiles.SiteACLValidator<ChangeForUser>();
							}
							ChangeForUser changeForUser = new ChangeForUser(userProfileSiteMembershipChange, oneChange.RecordId);
							siteACLValidator.AddSite(userProfileSiteMembershipChange.SourceReference, changeForUser);
							list.Add(changeForUser);
						}
						if (oneChange is UserProfileWebLogChange userProfileWebLogChange)
						{
							using SPSite sPSite = new SPSite(userProfileWebLogChange.PermaLink);
							string text = sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
							if (!string.IsNullOrEmpty(text))
							{
								if (siteACLValidator == null)
								{
									siteACLValidator = new Microsoft.Office.Server.UserProfiles.SiteACLValidator<ChangeForUser>();
								}
								ChangeForUser changeForUser2 = new ChangeForUser(userProfileWebLogChange, userProfileWebLogChange.RecordId);
								siteACLValidator.AddSite(text, changeForUser2);
								list.Add(changeForUser2);
							}
						}
						userProfileChangeCollection.Add(oneChange);
					}
				}
				if (userProfileChangeCollection != null && userProfileChangeCollection.Count > 0)
				{
					userProfileChangeDictionary.Add(num, userProfileChangeCollection);
				}
				if (siteACLValidator != null)
				{
					foreach (ChangeForUser item in siteACLValidator.TrimmedMemberships())
					{
						list.Remove(item);
					}
					foreach (ChangeForUser item2 in list)
					{
						userProfileChangeDictionary[item2.UserID].Remove(item2.Change);
					}
				}
				return userProfileChangeDictionary;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869051510u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetColleagueChanges() Exception (UserId = '{0}'): {1}", m_Guid, ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs31"));
			}
		}
	}

	internal void UpdateUserProfileChange(ChangeTypes changeType, ObjectTypes objectType, object oldValueData, object newValueData)
	{
		if (!HasFullAccessRights)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs30"));
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateUserProfileEvent");
		sqlCommand.CommandTimeout = 180;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
		sqlCommand.Parameters.Add("@ChangeType", SqlDbType.Int).Value = (int)changeType;
		sqlCommand.Parameters.Add("@ObjectType", SqlDbType.Int).Value = (int)objectType;
		sqlCommand.Parameters.Add("@Data", SqlDbType.Variant).Value = oldValueData;
		sqlCommand.Parameters.Add("@NewData", SqlDbType.Variant).Value = newValueData;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1651783531u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.UpdateUserProfileChange() Exception (UserId = '{0}'): {1}", m_Guid, ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs31"));
		}
	}

	internal void CreateUserProfileChangeUnValidated(ChangeTypes changeType, ObjectTypes objectType, object newValueData, Privacy itemSecurity)
	{
		CreateUserProfileInternal(changeType, objectType, -1, newValueData, itemSecurity);
	}

	private void CreateUserProfileInternal(ChangeTypes changeType, ObjectTypes objectType, int propertyID, object newValueData, Privacy itemSecurity)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_AddUserProfileEvent");
		sqlCommand.CommandTimeout = 180;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_RecordId;
		sqlCommand.Parameters.Add("@ChangeType", SqlDbType.Int).Value = (int)changeType;
		sqlCommand.Parameters.Add("@ObjectType", SqlDbType.Int).Value = (int)objectType;
		sqlCommand.Parameters.Add("@ItemSecurity", SqlDbType.Int).Value = (int)itemSecurity;
		if (propertyID != -1)
		{
			sqlCommand.Parameters.Add("@PropertyID", SqlDbType.Int).Value = propertyID;
		}
		sqlCommand.Parameters.Add("@Data", SqlDbType.Variant).Value = newValueData;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(897087539u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.CreateUserProfileChange() Exception (UserId = '{0}'): {1}", m_Guid, ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs31"));
		}
	}

	internal static bool IsWindowsAccountName(string accountName)
	{
		return accountName.IndexOf(':') == -1;
	}

	internal void AppendCanCreatePersonalSiteDiagnosticInformation(StringBuilder sb)
	{
		MySiteInstantiationManager.UserPersonalSiteInstantiationContext.AppendCanCreatePersonalSiteDiagnosticInformation(sb);
	}

	internal void UpdatePersonalSiteCapabilities(PersonalSiteCapabilities capabilities)
	{
		try
		{
			UserProfileValueCollection userProfileValueCollection = this["SPS-PersonalSiteCapabilities"];
			userProfileValueCollection.SetUnvalidatedValue(capabilities, setDirty: true);
			if (userProfileValueCollection.IsDirty)
			{
				Commit(allowUnsafeUpdates: true);
				UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(m_objManager.UserProfileApplicationProxy, UserProfileManager.PartitionID);
				userProfileConfigManager.ProfilePropertyManager.Reset();
				ULS.SendTraceTag(2470617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.UpdatePersonalSiteCapabilities Updating value for user: {0} value: {1}", this["AccountName"].Value, capabilities.ToString());
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1853121u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfile.UpdatePersonalSiteCapabilities silently failed with the following reason: {0}", ex);
		}
	}

	internal void UpdatePersonalSiteInstantiationState(PersonalSiteInstantiationState instantiationState, bool allowUnsafeUpdates)
	{
		try
		{
			SetProfileFieldUnvalidatedValue("SPS-PersonalSiteInstantiationState", instantiationState, setDirty: true);
			Commit(allowUnsafeUpdates);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2418634u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "UserProfile.UpdatePersonalSiteInstantiationState failed with the following reason: {0}", ex);
			throw;
		}
	}

	internal SPSite GetPersonalSite(Microsoft.Office.Server.UserProfiles.GetPersonalSiteOptions options)
	{
		m_strPersonalSiteUrl = MakePersonalSiteUrl();
		if (!string.IsNullOrEmpty(m_strPersonalSiteUrl) && IsLocalRegionPersonalSite)
		{
			SPSite sPSite = null;
			try
			{
				sPSite = new SPSite(m_strPersonalSiteUrl);
				if (Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(sPSite.Url).IndexOf(m_strPersonalSiteUrl, StringComparison.Ordinal) < 0)
				{
					sPSite.Close();
					return null;
				}
				if (!options.HasFlag(Microsoft.Office.Server.UserProfiles.GetPersonalSiteOptions.NoRootWebLoad))
				{
					_ = sPSite.RootWeb.ID;
				}
				EnsureMySiteUpgradeBitIsFalse();
				return sPSite;
			}
			catch (Exception ex)
			{
				if (SPSite.Exists(new Uri(m_strPersonalSiteUrl)))
				{
					ULS.SendTraceTag(1869051512u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.PersonalSite Exception while loading site '{0}': {1}", m_strPersonalSiteUrl, ex);
				}
				sPSite?.Close();
			}
		}
		return null;
	}

	private static string AppendMySiteToUrl(string url)
	{
		return url + SPUtility.ContextLayoutsFolder + "/MySite.aspx";
	}

	internal bool IsFollowingHybridSetting()
	{
		if (ServerApplication.IsSPO)
		{
			return false;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		if ((proxy.UserProfileApplication.RemotePersonalSitePages & Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.SitesPage) == Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.SitesPage)
		{
			return IsPersonalSiteHybridRemote;
		}
		return false;
	}

	private void InitPictureFileProperties()
	{
		if (m_pictureFilePropertiesInited)
		{
			return;
		}
		m_pictureFilePropertiesInited = true;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			string text = this["PictureURL"].Value as string;
			if (string.IsNullOrEmpty(text))
			{
				return;
			}
			using SPSite sPSite = new SPSite(text);
			using SPWeb sPWeb = sPSite.OpenWeb();
			Uri uri = new Uri(text);
			if (sPWeb.GetFileOrFolderObject(uri.AbsolutePath) is SPFile sPFile)
			{
				m_bIsPictureFileImportedFromExchange = sPSite.WebApplication.UserPhotoImportEnabled && Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsPictureImportEnabled(sPFile);
				m_PictureFileLastModifiedTime = sPFile.TimeLastModified;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2208655u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.InitPictureFileProperties() Exception: {0}", ex);
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
	}

	internal void UpdatePictureTimestamp(bool allowUnsafeUpdates)
	{
		UpdatePictureUrlAndTimestamp(string.Empty, HasPlaceholderPicture, PictureImportEnabled, allowUnsafeUpdates, updateTimestampOnly: true);
	}

	internal void UpdatePictureUrlAndTimestamp(string pictureUrl, bool allowUnsafeUpdates)
	{
		UpdatePictureUrlAndTimestamp(pictureUrl, HasPlaceholderPicture, PictureImportEnabled, allowUnsafeUpdates);
	}

	internal void UpdatePictureUrlAndTimestamp(string pictureUrl, bool isPlaceholderPicture, bool allowUnsafeUpdates)
	{
		UpdatePictureUrlAndTimestamp(pictureUrl, isPlaceholderPicture, PictureImportEnabled, allowUnsafeUpdates);
	}

	internal void UpdatePictureUrlAndTimestamp(string pictureUrl, bool isPlaceholderPicture, bool isExchangeSyncedPicture, bool allowUnsafeUpdates)
	{
		UpdatePictureUrlAndTimestamp(pictureUrl, isPlaceholderPicture, isExchangeSyncedPicture, allowUnsafeUpdates, updateTimestampOnly: false);
	}

	private void UpdatePictureUrlAndTimestamp(string pictureUrl, bool isPlaceholderPicture, bool isExchangeSyncedPicture, bool allowUnsafeUpdates, bool updateTimestampOnly)
	{
		uint startTag = TaggingUtilities.ReserveTag(5592931u);
		uint successTag = TaggingUtilities.ReserveTag(5592960u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592961u);
		string scenarioName = "EditUserProfile_UpdatePictureUrlAndTimestamp";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			if (!updateTimestampOnly)
			{
				ProfileValueCollectionBase profileValueCollectionBase = this["PictureURL"];
				if (profileValueCollectionBase != null)
				{
					profileValueCollectionBase.Value = pictureUrl;
				}
				HasPlaceholderPicture = isPlaceholderPicture;
				PictureImportEnabled = isExchangeSyncedPicture;
			}
			PictureTimestamp = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentTimestampQueryParameter();
			Commit(allowUnsafeUpdates);
		});
		sPReliabilityMonitor.Success();
	}

	[ClientCallable]
	public void ShareAllSocialData(bool shareAll)
	{
		if (shareAll)
		{
			SetProfileFieldUnvalidatedValue("SPS-PrivacyPeople", true, setDirty: true);
			SetProfileFieldUnvalidatedValue("SPS-PrivacyActivity", Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.All, setDirty: true);
		}
		else
		{
			SetProfileFieldUnvalidatedValue("SPS-PrivacyPeople", false, setDirty: true);
			SetProfileFieldUnvalidatedValue("SPS-PrivacyActivity", Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.None, setDirty: true);
		}
		Commit();
	}

	/// <summary>Gets an array of user profiles representing users who report directly to this user.</summary>
	public UserProfile[] GetDirectReports()
	{
		if (!m_bReportsInited)
		{
			LoadOrganizationalUsers();
		}
		return m_usersReports;
	}

	internal UserProfile[] GetDirectReportsFromCache()
	{
		LoadDirectReportsFromHierarchyCache();
		if (m_CachedDirectReports == null)
		{
			long lFailedCount = 0L;
			List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objManager, m_CachedDirectReportIDs, includeNullsForUnresolvableUsers: false, ref lFailedCount);
			m_CachedDirectReports = bulkUserProfiles.ToArray();
		}
		return m_CachedDirectReports;
	}

	internal List<long> GetDirectReportRecordIDsFromCache()
	{
		LoadDirectReportsFromHierarchyCache();
		return m_CachedDirectReportIDs;
	}

	private void LoadDirectReportsFromHierarchyCache()
	{
		if (m_bDirectReportsCached)
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.ProfileMasterCache profileMasterCache = Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(SPServiceContext.Current);
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForUser = profileMasterCache.GetProfileTreeNodeForUser(base.RecordId);
		if (profileTreeNodeForUser.HasChildren)
		{
			foreach (IHierarchyData child in profileTreeNodeForUser.GetChildren())
			{
				Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)child.Item;
				m_CachedDirectReportIDs.Add(profileTreeNodeBase.RecordId);
			}
		}
		m_bDirectReportsCached = true;
	}

	/// <summary>Gets an array of user profiles representing users who report to the same manager as this user.</summary>
	public UserProfile[] GetPeers()
	{
		if (!m_bReportsInited)
		{
			LoadOrganizationalUsers();
		}
		return m_usersPeers;
	}

	internal UserProfile[] GetPeersFromCache()
	{
		LoadPeersFromHierarchyCache();
		if (m_CachedPeers == null)
		{
			long lFailedCount = 0L;
			List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objManager, m_CachedPeerIDs, includeNullsForUnresolvableUsers: false, ref lFailedCount);
			m_CachedPeers = bulkUserProfiles.ToArray();
		}
		return m_CachedPeers;
	}

	internal List<long> GetPeerRecordIDsFromCache()
	{
		LoadPeersFromHierarchyCache();
		return m_CachedPeerIDs;
	}

	private void LoadPeersFromHierarchyCache()
	{
		if (m_bPeersCached)
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.ProfileMasterCache profileMasterCache = Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache(SPServiceContext.Current);
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForUser = profileMasterCache.GetProfileTreeNodeForUser(base.RecordId);
		IHierarchyData parent = profileTreeNodeForUser.GetParent();
		if (parent != null)
		{
			Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)parent.Item;
			foreach (IHierarchyData child in profileTreeNodeBase.GetChildren())
			{
				Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase2 = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)child.Item;
				if (profileTreeNodeBase2.RecordId != base.RecordId)
				{
					m_CachedPeerIDs.Add(profileTreeNodeBase2.RecordId);
				}
			}
		}
		m_bPeersCached = true;
	}

	/// <summary>Gets the user profile representing this user’s manager.</summary>
	public UserProfile GetManager()
	{
		if (!m_bReportsInited)
		{
			LoadOrganizationalUsers();
		}
		return m_usersManager;
	}

	/// <summary>Gets an array of user profiles representing users who are extended reports of this user.</summary>
	public UserProfile[] GetExtendedReports()
	{
		if (!m_bExtendedReportsInited)
		{
			LoadExtendedReportsForUser();
		}
		return m_usersExtendedReports;
	}

	internal void LoadOrganizationFromHierarchyCache()
	{
		LoadOrganizationFromHierarchyCache(delayLoadPeersIfUserHasDirectReports: false);
	}

	internal void LoadOrganizationFromHierarchyCache(bool delayLoadPeersIfUserHasDirectReports)
	{
		LoadManagersFromHierarchyCache();
		LoadDirectReportsFromHierarchyCache();
		LoadPeersFromHierarchyCache();
		bool flag = m_CachedManagers == null;
		bool flag2 = m_CachedDirectReports == null;
		bool flag3 = m_CachedPeers == null && (!delayLoadPeersIfUserHasDirectReports || m_CachedDirectReportIDs.Count == 0);
		List<long> list = new List<long>();
		if (flag)
		{
			list.AddRange(m_CachedManagerIDs);
		}
		if (flag2)
		{
			list.AddRange(m_CachedDirectReportIDs);
		}
		if (flag3)
		{
			list.AddRange(m_CachedPeerIDs);
		}
		if (list.Count > 0)
		{
			long lFailedCount = 0L;
			List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objManager, list, includeNullsForUnresolvableUsers: false, ref lFailedCount);
			if (flag)
			{
				m_CachedManagers = GetMatchingUsers(m_CachedManagerIDs, bulkUserProfiles);
			}
			if (flag2)
			{
				m_CachedDirectReports = GetMatchingUsers(m_CachedDirectReportIDs, bulkUserProfiles);
			}
			if (flag3)
			{
				m_CachedPeers = GetMatchingUsers(m_CachedPeerIDs, bulkUserProfiles);
			}
		}
	}

	private UserProfile[] GetMatchingUsers(List<long> recordIDs, List<UserProfile> users)
	{
		List<UserProfile> list = new List<UserProfile>();
		foreach (long recordID in recordIDs)
		{
			foreach (UserProfile user in users)
			{
				if (user.RecordId == recordID)
				{
					list.Add(user);
					break;
				}
			}
		}
		return list.ToArray();
	}

	private void LoadOrganizationalUsers()
	{
		using (new SPMonitoredScope("UserProfile.RetrieveDirectReports", TraceSeverity.Medium))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetUserReportToData");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@UserID", SqlDbType.UniqueIdentifier).Value = m_Guid;
			sqlCommand.Parameters.Add("@Collation", SqlDbType.NVarChar, 60).Value = DBNull.Value;
			m_bReportsInited = true;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				List<UserProfile> list = new List<UserProfile>();
				while (sqlDataReader.Read())
				{
					UserProfile safeUserProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_objManager, sqlDataReader);
					if (safeUserProfile != null)
					{
						list.Add(safeUserProfile);
					}
				}
				m_usersReports = list.ToArray();
				if (sqlDataReader.NextResult() && sqlDataReader.Read())
				{
					m_usersManager = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_objManager, sqlDataReader);
				}
				list.Clear();
				if (sqlDataReader.NextResult())
				{
					while (sqlDataReader.Read())
					{
						UserProfile safeUserProfile2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_objManager, sqlDataReader);
						if (safeUserProfile2 != null)
						{
							list.Add(safeUserProfile2);
						}
					}
				}
				m_usersPeers = list.ToArray();
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869051513u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.LoadOrganizationalUsers() Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs32"));
			}
		}
	}

	private void LoadExtendedReportsForUser()
	{
		using (new SPMonitoredScope("UserProfile.RetrieveExtendedReports", TraceSeverity.Medium))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetExtendedReportsForUser");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = AccountName;
			m_bExtendedReportsInited = true;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				List<UserProfile> list = new List<UserProfile>();
				while (sqlDataReader.Read())
				{
					UserProfile safeUserProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_objManager, sqlDataReader);
					if (safeUserProfile != null)
					{
						list.Add(safeUserProfile);
					}
				}
				m_usersExtendedReports = list.ToArray();
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1651324210u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.LoadExtendedReportsForUser() Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs38"));
			}
		}
	}

	/// <summary>Returns a list of values for the user profile property with the specified name.</summary>
	/// <param name="propName"></param>
	public override ProfileValueCollectionBase GetProfileValueCollection(string propName)
	{
		return this[propName];
	}

	[ClientCallable]
	public void SetMySiteFirstRunExperience(int value)
	{
		MySiteFirstRunExperience = value;
		Commit();
	}

	private void EnsureMySiteUpgradeBitIsFalse()
	{
		UserProfileValueCollection userProfileValueCollection = this["SPS-MySiteUpgrade"];
		if (userProfileValueCollection.Value.Equals(false))
		{
			return;
		}
		string text = (string)this["AccountName"].Value;
		try
		{
			ULS.SendTraceTag(1869051750u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfile.EnsureMySiteUpgradeBitIsFalse for user '{0}'.", text);
			userProfileValueCollection.SetUnvalidatedValue(null);
			Microsoft.Office.Server.UserProfiles.UserProfileUpdateWrapper userProfileUpdateWrapper = new Microsoft.Office.Server.UserProfiles.UserProfileUpdateWrapper(m_Guid, text, 0, base.ProfileSubtype.Name);
			userProfileUpdateWrapper.AddProperty(userProfileValueCollection, Privacy.NotSet);
			UpdateProfile(userProfileUpdateWrapper, bBypassCanary: true);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869051751u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfile.EnsureMySiteUpgradeBitIsFalse silently ignored exception for user '{0}': {1}", text, ex);
		}
	}

	private void set_ID(Guid value)
	{
		m_Guid = value;
		SetProfileFieldUnvalidatedValue("UserProfile_GUID", value, setDirty: false);
	}

	private void set_SID()
	{
		set_SID(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, AccountName, IsWindowsAccount));
	}

	private void set_SID(byte[] sid)
	{
		m_bSID = sid;
		SetProfileFieldUnvalidatedValue("SID", m_bSID, setDirty: false);
	}
}
