using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data.SqlClient;
using System.DirectoryServices;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.Utilities.Win32;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileGlobal
{
	internal const string PROFILE_TABLE_PropertyListLoc = "PropertyListLoc";

	internal const string strSiteError = "SPSSITEERROR";

	internal const string ADMIN_ListPartitionedTables = "proc_Admin_ListPartitionedTables";

	internal const string PROFILE_ClaimsMigrateMemberGroup = "profile_ClaimsMigrateMemberGroup";

	internal const string PROFILE_ClaimsMigrateUserProfile = "profile_ClaimsMigrateUserProfile";

	internal const string PRIVACY_DeletePolicy = "privacy_deletePolicy";

	internal const string PRIVACY_UpdatePolicy = "privacy_updatePolicy";

	internal const string PRIVACY_GetAllPolicy = "privacy_getAllPolicy";

	internal const string PRIVACY_GetFeaturePolicy = "privacy_getFeaturePolicy";

	internal const string PROFILE_GetViewerRights = "profile_GetViewerRights";

	internal const string PROFILE_GetPersonalSiteInfo = "profile_GetPersonalSiteInfo";

	internal const string PROFILE_RemoveUser = "profile_RemoveUser";

	internal const string PROFILE_RemoveUser_fltUserProfileUPNRenaming = "profile_RemoveUser_fltUserProfileUPNRenaming";

	internal const string PROFILE_EnumerateUsers = "profile_EnumUsers";

	internal const string PROFILE_EnumerateUsers_Full = "profile_EnumUsers_Full";

	internal const string PROFILE_EnumerateProfiles = "profile_EnumProfiles";

	internal const string PROFILE_EnumerateProfileChanges = "profile_EnumProfileChanges";

	internal const string PROFILE_EnumerateDNs = "profile_EnumDNs";

	internal const string PROFILE_EnumerateUsersForBDCImport = "profile_EnumerateUsersForBDCImport";

	internal const string PROFILE_GetCurrentChangeToken = "profile_GetCurrentChangeToken";

	internal const string PROFILE_GetUserProfileByPropertyValue = "profile_GetUserProfileByPropertyValue";

	internal const string PROFILE_LookupUserDirectoryIds = "profile_LookupUserDirectoryIds";

	internal const string PROFILE_GetUserData = "profile_GetUserProfileData";

	internal const string PROFILE_GetCommonManager = "profile_GetCommonManager";

	internal const string PROFILE_GetMultiloginAccounts = "profile_GetMultiloginAccounts";

	internal const string PROFILE_GetUserGuid = "profile_GetUserGUID";

	internal const string PROFILE_UpdateUserBlobData = "profile_UpdateUserProfileBlobData";

	internal const string PROFILE_UpdateUserData = "profile_UpdateUserProfileData";

	internal const string PROFILE_GetProfileCount = "profile_GetProfileCount";

	internal const string PROFILE_GetOrgProfileCount = "profile_GetOrganizationProfileCount";

	internal const string PROFILE_GetUserEvents = "profile_GetUserEvents";

	internal const string PROFILE_GetOrganizationEvents = "profile_GetOrganizationEvents";

	internal const string PROFILE_GetColleagueEvents = "profile_GetUserColleagueEvents";

	internal const string PROFILE_AddUserProfileEvents = "profile_AddUserProfileEvent";

	internal const string PROFILE_GenerateAnniversaryEvents = "profile_GenerateAnniversaryEvents";

	internal const string PROFILE_DeleteUserEvents = "profile_DeleteUserEvents";

	internal const string PROFILE_GetAccountFormat = "profile_GetUserFormat";

	internal const string PROFILE_DirectReports = "profile_GetUserReportToData";

	internal const string PROFILE_ExtendedReports = "profile_GetExtendedReportsForUser";

	internal const string PROFILE_GetListSync = "profile_GetSharedListSync";

	internal const string PROFILE_SetListSync = "profile_UpdateSharedListSync";

	internal const string PROFILE_sr_UserRecordID = "profile_sr_UserRecordID";

	internal const string PROFILE_MigrateUserProfile = "profile_MigrateUserProfile";

	internal const string PROFILE_GetMyOrganizations = "profile_GetOrganizationMembershipForUser";

	internal const string PROFILE_GetImmediateMembers = "profile_GetOrganizationMemberships";

	internal const string PROFILE_GetOrganizationalInfo = "profile_GetOrganizationalInfo";

	internal const string PROFILE_GetOrganizationMembershipsForUsers = "proc_GetOrganizationMembershipsForUsers";

	internal const string PROFILE_UpdateOrganizationProfileData = "profile_UpdateOrganizationProfileData";

	internal const string PROFILE_AddUserToOrganization = "profile_AddUserToOrganization";

	internal const string PROFILE_RemoveUserFromOrganization = "profile_RemoveUserFromOrganization";

	internal const string PROFILE_GetOrganizationMembersCount = "profile_OrganizationMembersCount";

	internal const string PROFILE_GetOrganizationData = "profile_GetOrganizationData";

	internal const string PROFILE_GetSuggestions = "profile_Suggestions_Get";

	internal const string PROFILE_UpdateSuggestion = "profile_suggestions_update";

	internal const string PROFILE_DeleteSuggestion = "profile_suggestions_delete";

	internal const string PROFILE_DeleteMultipleSuggestions = "profile_suggestions_deletemultiple";

	internal const string PROFILE_SearchUserHierarchy = "proc_Profile_SearchUserHierarchy";

	internal const string PROFILE_SearchOrganizationHierarchy = "proc_Profile_SearchOrganizationHierarchy";

	internal const string PROFILE_SearchUserWithoutHierarchy = "proc_Profile_SearchUser";

	internal const string PROFILE_GetUsers = "profile_GetUsers";

	internal const string PROFILE_GetInterestedUsers = "profile_GetInterestedUsers";

	internal const string PROFILE_ResetDNLookupTable = "profile_ResetDNLookupTable";

	internal const string PROFILE_CleanupDNLookupTable = "profile_CleanupDNLookupTable";

	internal const string PROFILE_UpdateDNContactEntry = "profile_UpdateDNContactEntry";

	internal const string PROFILE_UpdateStagingPersonProperty = "profile_UpdateStagingPersonProperty";

	internal const string PROFILE_MarkUserForDeletion = "profile_MarkUserForDeletion";

	internal const string PROFILE_MarkUserForDeletion_fltUserProfileUPNRenaming = "profile_MarkUserForDeletion_fltUserProfileUPNRenaming";

	internal const string PROFILE_GetDNFromAccountName = "profile_GetDNFromAccountName";

	internal const string IMPORTEXPORT_ImportMembers = "ImportExport_ImportMembers";

	internal const string IMPORT_GetImportMembers = "Import_GetImportMembers";

	internal const string IMPORT_UpdateImportMembers = "Import_UpdateImportMembers";

	internal const string IMPORTEXPORT_PostImportUserProperties = "ImportExport_PostImportUserProperties";

	internal const string IMPORT_PostImportUserProperties = "Import_PostImportUserProperties";

	internal const string IMPORTEXPORT_PostImportMembers = "ImportExport_PostImportMembers";

	internal const string IMPORT_PostImportMembers = "Import_PostImportMembers";

	internal const string IMPORTEXPORT_PurgeNonimportedObjects = "ImportExport_PurgeNonimportedObjects";

	internal const string IMPORTEXPORT_PurgeNonimportedObjects_fltUserProfileUPNRenaming = "ImportExport_PurgeNonimportedObjects_fltUserProfileUPNRenaming";

	internal const string IMPORTEXPORT_GetNonimportedObjects = "ImportExport_GetNonimportedObjects";

	internal const string PROFILE_SearchUsers = "proc_Profile_SearchUser";

	internal const string PROFILE_SearchOrganizations = "proc_Profile_SearchOrganization";

	internal const string PROFILE_SearchMemberGroups = "proc_Profile_SearchMemberGroup";

	internal const string PROFILE_ResolveUser = "proc_Profile_ResolveUser";

	internal const string PROFILE_ResolveOrganization = "proc_Profile_ResolveOrganization";

	internal const string PROFILE_ResolveMemberGroup = "proc_Profile_ResolveMemberGroup";

	internal const string PROFILE_GetProfileStatistics = "profile_Admin_GetProfileStatistics";

	internal const string PROFILE_GetAudienceStatistics = "profile_Admin_GetAudienceStatistics";

	internal const string VISITOR_GroupKey = "vti_associatevisitorgroup";

	internal const string OWNER_GroupKey = "vti_associateownergroup";

	internal const string MYSITE_PERSONALDOCUMENTS_LISTID = "c_MySitePersonalDocumentsListId";

	internal const string MYSITE_MYDOCUMENTS_LISTID = "c_MySiteMyDocumentsListId";

	internal const string ASPXFILENAME_MySite = "MySite.aspx";

	internal const string ASPXFILENAME_Thoughts = "thoughts.aspx";

	internal const string ASPXFILENAME_FollowedTags = "followedtags.aspx";

	internal const string PROFILEIMAGE_SUFFIX_LARGE = "_LThumb";

	internal const string PROFILEIMAGE_SUFFIX_MEDIUM = "_MThumb";

	internal const string PROFILEIMAGE_SUFFIX_SMALL = "_SThumb";

	internal const string CS_PEOPLE_IMPORT = "PEOPLE_IMPORT";

	internal const string CS_PEOPLE_DL_IMPORT = "PEOPLE_DL_IMPORT";

	internal const string SRCH_PRJ_PROFILE_IMPORT = "ProfileImport";

	internal const string USER_PROFILE_NAME = "UserProfile";

	internal const string PROFILE_AddLeader = "profile_AddLeader";

	internal const string PROFILE_RemoveLeader = "profile_RemoveLeader";

	internal const string PROFILE_GetLeaders = "profile_GetLeaders";

	internal const string PROFILE_ADImportGetDCMapping = "profile_ADImportGetDCMapping";

	internal const string PROFILE_ADImportGetDCMappingByStartTime = "profile_ADImportGetDCMappingByStartTime";

	internal const string PROFILE_ADImportAddDCMapping = "profile_ADImportAddDCMapping";

	internal const string PROFILE_ADImportRemoveDCMapping = "profile_ADImportRemoveDCMapping";

	internal const string PROFILE_ADImportRemoveDCMappingProperty = "profile_ADImportRemoveDCMappingProperty";

	internal const string PROFILE_ADImportUpdateDCMappingSyncCookie = "profile_ADImportUpdateDCMappingSyncCookie";

	internal const string PROFILE_ADImportResetDCMappingSyncCookie = "profile_ADImportResetDCMappingSyncCookie";

	internal const string PROFILE_ADImportUpdateDCMappingStartTime = "profile_ADImportUpdateDCMappingStartTime";

	internal const string PROFILE_ADImportUpdateDCMappingEndTime = "profile_ADImportUpdateDCMappingEndTime";

	internal const string PROFILE_ADImportUpdateDCMappingCredentials = "profile_ADImportUpdateDCMappingCredentials";

	internal const string PROFILE_ADImportUpdateDCMappingExtendedProperties = "profile_ADImportUpdateDCMappingExtendedProperties";

	internal const string PROFILE_ADImportAddFailedItems = "profile_ADImportAddFailedItems";

	internal const string PROFILE_ADImportGetFailedItems = "profile_ADImportGetFailedItems";

	internal const string PROFILE_ADImportGetCurrentRunFailedItems = "profile_ADImportGetCurrentRunFailedItems";

	internal const string PROFILE_ADImportRemoveFailedItems = "profile_ADImportRemoveFailedItems";

	internal const string PROFILE_ADImportRemoveAllFailedItems = "profile_ADImportRemoveAllFailedItems";

	internal const string PROFILE_ADImportAddProfileExportItems = "profile_ADImportAddProfileExportItems";

	internal const string PROFILE_ADImportGetProfileExportItems = "profile_ADImportGetProfileExportItems";

	internal const string PROFILE_ADImportRemoveProfileExportItems = "profile_ADImportRemoveProfileExportItems";

	internal const string PROFILE_ADImportGetProfileStatistics = "profile_ADImportGetProfileStatistics";

	internal const string PROFILE_ADImportGetDCFromPartitionID = "profile_ADImportGetDCFromPartitionID";

	internal const string PROFILE_ADImportGetDCFromPartitionID_fltUserProfileUPNRenaming = "profile_ADImportGetDCFromPartitionID_fltUserProfileUPNRenaming";

	internal const string PROFILE_ADImportGetPropertyMappingForDC = "profile_ADImportGetPropertyMappingForDC";

	internal const string PROFILE_ADImportAddDCPropertyMapping = "profile_ADImportAddDCPropertyMapping";

	internal const string PROFILE_ADImportRemovePropertyMapping = "profile_ADImportRemovePropertyMapping";

	internal const string PROFILE_ADImportGetConstantPropertyMappingForDC = "profile_ADImportGetConstantPropertyMappingForDC";

	internal const string PROFILE_ADImportAddDCConstantPropertyMapping = "profile_ADImportAddDCConstantPropertyMapping";

	internal const string PROFILE_ADImportRemoveConstantPropertyMapping = "profile_ADImportRemoveConstantPropertyMapping";

	internal const int V_LIST_VERSION_CONFLICT = -2130246326;

	internal const int TP_E_VERSIONCONFLICT = -2130575339;

	internal const int TP_E_MD_VERSION_CONFLICT = -2130575305;

	internal const int TP_E_DOCALREADYEXISTS = -2130575257;

	internal const int TP_E_LISTITEMDELETED = -2130575338;

	private const string SHAREPOINT_SYSTEM_LOGIN = "SHAREPOINT\\system";

	internal const string generalizedDateTimeFormat = "yyyyMMddHHmmss.0Z";

	internal const string utcDateTimeFormat = "yyMMddHHmmssZ";

	internal const char EDITOR_MULTIVALUE_SEPARATOR = ';';

	private const string THREADCONTEXT_FollowedCounts = "THREADCONTEXT_FollowedCounts";

	internal static Regex regExForUnescapedOU = new Regex("OU\\s*=\\s*(?<1>[^\",]+)(?=,)", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	private static readonly Regex regExForOU = new Regex("OU\\s*[\\\\]*=\\s*(?<1>[^\",]+)(?=\\\\,)", RegexOptions.Compiled | RegexOptions.CultureInvariant);

	internal static string ProfileDatabaseProvisioningScriptPath => SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\SPS\\ProfileSRP.sql");

	internal static string PROFILEIMAGE_DEFAULT_LARGE
	{
		get
		{
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				return "PersonPlaceholder.200x150x32.png";
			}
			return "O14_person_placeHolder_192.png";
		}
	}

	internal static string PROFILEIMAGE_DEFAULT_MEDIUM
	{
		get
		{
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				return "PersonPlaceholder.96x96x32.png";
			}
			return "O14_person_placeHolder_96.png";
		}
	}

	internal static string PROFILEIMAGE_DEFAULT_SMALL
	{
		get
		{
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				return "PersonPlaceholder.32x32x32.png";
			}
			return "O14_person_placeHolder_32.png";
		}
	}

	internal static bool IsUserAnonymous
	{
		get
		{
			HttpContext current = HttpContext.Current;
			if (current != null)
			{
				if (current.User.Identity is WindowsIdentity windowsIdentity)
				{
					return windowsIdentity.IsAnonymous;
				}
				if (current.User.Identity is IClaimsIdentity claimsIdentity)
				{
					return !claimsIdentity.IsAuthenticated;
				}
			}
			return false;
		}
	}

	internal static bool UseEnhancedBrowserCachingForUserPhotos
	{
		get
		{
			bool result = true;
			if (SPContext.Current != null && SPContext.Current.Site != null)
			{
				SPWebApplication webApplication = SPContext.Current.Site.WebApplication;
				result = ShouldUseEnhancedBrowserCachingForUserPhotos(webApplication);
			}
			return result;
		}
	}

	internal static Guid? GetTermIdForTermString(CoreProperty prop, string termString)
	{
		if (string.IsNullOrEmpty(termString))
		{
			return null;
		}
		try
		{
			TermStore defaultKeywordsTermStore = prop.UserProfileApplicationProxy.GetTaxonomySession(prop.PartitionID).DefaultKeywordsTermStore;
			TermSet termSet = prop.TermSet;
			TermCollection termCollection = ((termSet == null) ? defaultKeywordsTermStore.GetTerms(termString, trimUnavailable: true) : termSet.GetTerms(termString, trimUnavailable: true));
			if (termCollection.Count == 0)
			{
				Term term = null;
				if (termSet != null)
				{
					if (termSet.IsOpenForTermCreation)
					{
						term = termSet.CreateTerm(termString, prop.UserProfileApplicationProxy.InstalledDefaultLanguage);
						termSet.TermStore.CommitAll();
					}
				}
				else
				{
					term = defaultKeywordsTermStore.KeywordsTermSet.CreateTerm(termString, prop.UserProfileApplicationProxy.InstalledDefaultLanguage);
					defaultKeywordsTermStore.KeywordsTermSet.TermStore.CommitAll();
				}
				return term?.Id;
			}
			return termCollection[0].Id;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1664641142u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetTermIdForTermString: Error retrieving TermID for string: {0}.", ex);
			return null;
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static string GetTermStringForTermId(CoreProperty prop, Guid termId)
	{
		TaxonomySession taxonomySession = prop.UserProfileApplicationProxy.GetTaxonomySession(prop.PartitionID);
		if (taxonomySession != null && taxonomySession.DefaultKeywordsTermStore != null)
		{
			Term term;
			try
			{
				term = taxonomySession.DefaultKeywordsTermStore.GetTerm(termId);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1681405805u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetTermStringForTermId: Error retrieving term string for termId: {0}.", ex);
				return null;
			}
			if (term != null)
			{
				return term.Name;
			}
		}
		return null;
	}

	internal static string GetOUFromDN(string distinguishedName)
	{
		if (distinguishedName != null && distinguishedName.Length > 4)
		{
			Match match = regExForOU.Match(distinguishedName);
			if (match.Success)
			{
				return match.Groups[1].ToString();
			}
		}
		return null;
	}

	internal static string GetMySiteOrCreateMySite(UserProfile userProfile)
	{
		return GetMySiteOrCreateMySite(SPServiceContext.Current, userProfile);
	}

	internal static string GetMySiteOrCreateMySite(SPServiceContext context, UserProfile userProfile)
	{
		string text = userProfile.MakePersonalSiteUrl();
		if (text == null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(context);
			if (proxy != null)
			{
				string mySitePortalUrl = proxy.GetMySitePortalUrl(SPUrlZone.Default, context);
				text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(mySitePortalUrl) + SPUtility.ContextLayoutsFolder + "/MySite.aspx";
			}
			else
			{
				text = "/" + SPUtility.ContextLayoutsFolder + "/MySite.aspx";
			}
		}
		return text;
	}

	internal static UserProfile GetSafeUserProfile(UserProfileManager userProfileManager, SqlDataReader dataReader)
	{
		return GetSafeUserProfileCore(userProfileManager, dataReader, hasTitle: true, null);
	}

	internal static UserProfile GetSafeUserProfileWithStatus(UserProfileManager userProfileManager, SqlDataReader dataReader)
	{
		return GetSafeUserProfileCore(userProfileManager, dataReader, hasTitle: false, null);
	}

	internal static UserProfile GetSafeUserProfile(UserProfileManager userProfileManager, SqlDataReader dataReader, bool hasTitle, string alternateRecordIdField)
	{
		return GetSafeUserProfileCore(userProfileManager, dataReader, hasTitle, alternateRecordIdField);
	}

	internal static UserProfile GetSafeUserProfileCore(UserProfileManager userProfileManager, SqlDataReader dataReader, bool hasTitle, string alternateRecordIdField)
	{
		object[] array = new object[dataReader.FieldCount];
		dataReader.GetValues(array);
		OrganizationProfile organizationProfileForUser = GetOrganizationProfileForUser(userProfileManager, dataReader);
		OrganizationProfile[] organizations = ((organizationProfileForUser != null) ? new OrganizationProfile[1] { organizationProfileForUser } : new OrganizationProfile[0]);
		return GetUserProfileFromUserProfileData(dataReader, userProfileManager, array, organizations, alternateRecordIdField, hasTitle);
	}

	private static UserProfile GetUserProfileFromUserProfileData(SqlDataReader dataReader, UserProfileManager userProfileManager, object[] userProfileData, OrganizationProfile[] organizations, string alternateRecordIdField, bool hasTitle)
	{
		Guid guid = (Guid)userProfileData[dataReader.GetOrdinal("UserID")];
		long recordId = (long)userProfileData[dataReader.GetOrdinal(string.IsNullOrEmpty(alternateRecordIdField) ? "RecordId" : alternateRecordIdField)];
		string safeString = GetSafeString(userProfileData[dataReader.GetOrdinal("NTName")]);
		string safeString2 = GetSafeString(userProfileData[dataReader.GetOrdinal("PreferredName")]);
		string safeString3 = GetSafeString(userProfileData[dataReader.GetOrdinal("Email")]);
		string safeString4 = GetSafeString(userProfileData[dataReader.GetOrdinal("SipAddress")]);
		int profileSubtypeId = (int)userProfileData[dataReader.GetOrdinal("ProfileSubtypeID")];
		string safeString5 = GetSafeString(userProfileData[dataReader.GetOrdinal("PictureUrl")]);
		try
		{
			if (hasTitle)
			{
				string safeString6 = GetSafeString(userProfileData[dataReader.GetOrdinal("PersonTitle")]);
				return new UserProfile(userProfileManager, safeString, safeString2, safeString3, safeString4, guid, recordId, profileSubtypeId, safeString5, safeString6, organizations);
			}
			return new UserProfile(userProfileManager, safeString, safeString2, safeString3, safeString4, guid, recordId, profileSubtypeId, safeString5, organizations);
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(1869052263u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetSafeUserProfileCore: Error loading UserProfile ({0}, {1}), user may no longer exist: {2}.", safeString, guid, ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1869052264u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetSafeUserProfileCore: Error loading UserProfile ({0}, {1}): {2}.", safeString, guid, ex2);
		}
		return null;
	}

	internal static ProfileBase[] BulkGetSafeUserProfiles(UserProfileManager userProfileManager, SqlDataReader dataReader)
	{
		Dictionary<long, object[]> dictionary = new Dictionary<long, object[]>();
		Dictionary<long, Dictionary<long, OrganizationProfile>> dictionary2 = new Dictionary<long, Dictionary<long, OrganizationProfile>>();
		while (dataReader.Read())
		{
			object[] array = new object[dataReader.FieldCount];
			dataReader.GetValues(array);
			long key = (long)array[dataReader.GetOrdinal("RecordId")];
			OrganizationProfile organizationProfileForUser = GetOrganizationProfileForUser(userProfileManager, dataReader);
			Dictionary<long, OrganizationProfile> value = null;
			dictionary2.TryGetValue(key, out value);
			if (value != null)
			{
				if (organizationProfileForUser != null && !value.ContainsKey(organizationProfileForUser.RecordId))
				{
					value.Add(organizationProfileForUser.RecordId, organizationProfileForUser);
				}
				continue;
			}
			dictionary.Add(key, array);
			Dictionary<long, OrganizationProfile> dictionary3 = new Dictionary<long, OrganizationProfile>();
			if (organizationProfileForUser != null)
			{
				dictionary3.Add(organizationProfileForUser.RecordId, organizationProfileForUser);
			}
			dictionary2.Add(key, dictionary3);
		}
		List<ProfileBase> list = new List<ProfileBase>();
		foreach (KeyValuePair<long, object[]> item in dictionary)
		{
			List<OrganizationProfile> list2 = new List<OrganizationProfile>(dictionary2[item.Key].Values);
			ProfileBase userProfileFromUserProfileData = GetUserProfileFromUserProfileData(dataReader, userProfileManager, item.Value, list2.ToArray(), null, hasTitle: true);
			if (userProfileFromUserProfileData != null)
			{
				list.Add(userProfileFromUserProfileData);
			}
		}
		return list.ToArray();
	}

	[Obsolete("This method is no longer supported.")]
	private static OrganizationProfile GetOrganizationProfileForUser(UserProfileManager userProfileManager, SqlDataReader dataReader)
	{
		OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(userProfileManager.UserProfileApplicationProxy, userProfileManager.PartitionID);
		return (OrganizationProfile)organizationProfileManager.GetSafeProfile(dataReader);
	}

	internal static string GetBaseMySiteUrl(UserProfile userProfile)
	{
		if (userProfile == null)
		{
			return null;
		}
		string text = null;
		try
		{
			text = (string)userProfile["PersonalSpace"].Value;
			text = ((!string.IsNullOrEmpty(text) && !(text == "SPSSITEERROR")) ? userProfile.MakePersonalSiteUrl() : userProfile.UserProfileManager.UserProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, userProfile.UserProfileManager.PartitionID));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052265u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error while trying to load My Site Url: {0}.", ex);
		}
		if (text != null)
		{
			return Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text);
		}
		return null;
	}

	internal static string SafeSqlLikeClauseLiteral(string inputSQL)
	{
		return SafeSqlLikeClauseLiteral(inputSQL, encodeApostrophe: true);
	}

	internal static string SafeSqlLikeClauseLiteral(string inputSQL, bool encodeApostrophe)
	{
		string text = inputSQL;
		if (encodeApostrophe)
		{
			text = text.Replace("'", "''");
		}
		text = text.Replace("[", "[[]");
		text = text.Replace("%", "[%]");
		return text.Replace("_", "[_]");
	}

	internal static string GetSafeString(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return string.Empty;
		}
		return objData.ToString();
	}

	internal static bool GetSafeBool(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return false;
		}
		if (objData is bool)
		{
			return (bool)objData;
		}
		return (int)objData == 1;
	}

	internal static object GetSafeObject(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return null;
		}
		return objData;
	}

	internal static Guid GetSafeGuid(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return Guid.Empty;
		}
		return (Guid)objData;
	}

	internal static decimal GetSafeDecimal(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return 0m;
		}
		return (decimal)objData;
	}

	internal static bool ByteValueEquals(byte[] a, byte[] b)
	{
		if (a == null || b == null)
		{
			return false;
		}
		if (a.Length != b.Length || a.Length > 256 || b.Length > 256)
		{
			return false;
		}
		for (int i = 0; i < a.Length; i = checked(i + 1))
		{
			if (!a[i].Equals(b[i]))
			{
				return false;
			}
		}
		return true;
	}

	internal static object ValidatedValue(object value, ProfileSubtypeProperty prop, PropertyDataType propDataType, UserFormat userFormat, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Microsoft.Office.Server.SiteContext si)
	{
		object result = null;
		string text = value as string;
		if (value == null || (text != null && string.IsNullOrEmpty(text)))
		{
			if (prop.IsRequired && !prop.IsImported && prop.IsUserEditable)
			{
				throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs5"));
			}
		}
		else
		{
			result = ValidatedSingleValue(value, prop, propDataType, userFormat, userProfileApplicationProxy, partitionID, si);
		}
		return result;
	}

	internal static object ValidatedSingleValue(object value, ProfileSubtypeProperty prop, PropertyDataType propDataType, UserFormat userFormat, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Microsoft.Office.Server.SiteContext si)
	{
		if (value is string text)
		{
			value = text.Trim();
		}
		if (prop.Name == "PersonalSpace")
		{
			value = ValidatedPersonalSite(value);
		}
		else if (prop.Name == "SPS-CalendarType" || prop.Name == "SPS-AltCalendarType")
		{
			value = ValidatedCalendarType(value);
		}
		else if (propDataType.IsHTML)
		{
			value = SafeHtmlWrapper.MakeSafe(value.ToString());
		}
		else if (propDataType.IsPerson)
		{
			value = ValidatedPerson(value, userFormat, userProfileApplicationProxy, partitionID);
		}
		else if (propDataType.IsEmail)
		{
			value = ValidatedEmail(value);
		}
		else if (propDataType.IsURL)
		{
			value = ValidatedUrl(value);
		}
		else
		{
			if (propDataType.Name == "timezone")
			{
				return ValidatedTimeZone(value);
			}
			if (prop.CoreProperty.IsTaxonomic)
			{
				return ValidatedTaxonomicValue(prop.CoreProperty, value);
			}
		}
		string text2 = propDataType.SqlType.ToUpperInvariant();
		switch (text2)
		{
		case "VARBINARY":
			if (!(value is byte[]))
			{
				throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs6"));
			}
			break;
		case "NVARCHAR":
		case "NTEXT":
			value = ValidatedString(prop, value, prop.CoreProperty.Length);
			break;
		case "INT":
		case "BIGINT":
		case "FLOAT":
			value = ValidatedNumber(value, text2, si.SiteCulture);
			break;
		case "UNIQUEIDENTIFIER":
			value = ValidatedGuid(value);
			break;
		case "SMALLDATETIME":
		case "DATETIME":
			value = ValidatedDate(value, propDataType, si);
			break;
		case "BIT":
			value = ValidatedBool(value);
			break;
		}
		return value;
	}

	internal static string GetUserProfileURL(string strIdentifier, string strValue)
	{
		return GetUserProfileURL(SPServiceContext.Current, strIdentifier, strValue);
	}

	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	internal static string GetUserProfileURL(ServerContext serverContext, string strIdentifier, string strValue)
	{
		return GetUserProfileURL(serverContext?.ServiceContext, strIdentifier, strValue);
	}

	internal static string GetUserProfileURL(SPServiceContext serviceContext, string strIdentifier, string strValue)
	{
		if (null == serviceContext)
		{
			return null;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetUserProfileURL(proxy, partitionID, strIdentifier, strValue);
	}

	internal static string GetUserProfileURL(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, string strIdentifier, string strValue)
	{
		if (null == proxy)
		{
			return null;
		}
		string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
		return GetUserProfileURL(mySitePortalUrl, strIdentifier, strValue);
	}

	internal static string GetUserProfileURL(string profileWebUrl, string strIdentifier, string strValue)
	{
		if (string.IsNullOrEmpty(profileWebUrl))
		{
			return null;
		}
		return Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(profileWebUrl) + GetProfilePage() + strIdentifier + (strIdentifier.Equals("?accountname=", StringComparison.OrdinalIgnoreCase) ? SPHttpUtility.UrlKeyValueEncode(strValue).Replace(":", "%3A") : SPHttpUtility.UrlKeyValueEncode(strValue));
	}

	internal static string GetProfilePage()
	{
		if (SupportsPersonImmersiveView())
		{
			return "PersonImmersive.aspx";
		}
		return "Person.aspx";
	}

	internal static bool SupportsPersonImmersiveView()
	{
		if (!ServerApplication.IsSPO)
		{
			return false;
		}
		bool result = false;
		if (SPContext.IsCurrentContextInitialized)
		{
			SPContext current = SPContext.Current;
			if (current != null)
			{
				SPWeb web = current.Web;
				if (web != null && web.Site != null && web.Site.Features != null)
				{
					Version value = new Version("15.0.30.0");
					SPFeature sPFeature = web.Site.Features[new Guid("49571CD1-B6A1-43a3-BF75-955ACC79C8D8")];
					result = sPFeature != null && sPFeature.Version.CompareTo(value) >= 0;
				}
			}
		}
		return result;
	}

	internal static bool IsUserLicensedOnlyForCloudStorage(SPContext context)
	{
		if (context != null && context.Site != null && context.Site.WebApplication != null && !context.Site.WebApplication.IsUserLicensedForEntity("MySites"))
		{
			return context.Site.WebApplication.IsUserLicensedForEntity("CloudStorage");
		}
		return false;
	}

	private static string GetThumbnailUrl(string profileImageUrl, string strNewSuffix)
	{
		string text = profileImageUrl;
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(profileImageUrl);
		string text2 = null;
		if (fileNameWithoutExtension.EndsWith("_SThumb", StringComparison.Ordinal))
		{
			text2 = "_SThumb";
		}
		if (fileNameWithoutExtension.EndsWith("_MThumb", StringComparison.Ordinal))
		{
			text2 = "_MThumb";
		}
		if (fileNameWithoutExtension.EndsWith("_LThumb", StringComparison.Ordinal))
		{
			text2 = "_LThumb";
		}
		checked
		{
			if (!string.IsNullOrEmpty(text2))
			{
				if (Uri.TryCreate(profileImageUrl, UriKind.Absolute, out var result))
				{
					int num = result.AbsolutePath.LastIndexOf('/');
					string path = result.AbsolutePath.Substring(num + 1);
					text = result.GetLeftPart(UriPartial.Authority) + result.AbsolutePath.Substring(0, num + 1) + Path.GetFileNameWithoutExtension(path).Replace(text2, strNewSuffix) + Path.GetExtension(path) + result.Query;
				}
				else
				{
					int startIndex = profileImageUrl.LastIndexOf(text2, StringComparison.Ordinal);
					text = profileImageUrl.Remove(startIndex, text2.Length).Insert(startIndex, strNewSuffix);
				}
			}
			if (!string.IsNullOrEmpty(text))
			{
				text = ServerApplication.GetCanonicalUrl(text);
				text = ServerApplication.GetMappedUrl(text);
			}
			return text;
		}
	}

	internal static string GetLargeThumbnailUrl(string profileImageUrl)
	{
		return GetThumbnailUrl(profileImageUrl, "_LThumb");
	}

	internal static string GetMediumThumbnailUrl(string profileImageUrl)
	{
		return GetThumbnailUrl(profileImageUrl, "_MThumb");
	}

	internal static string GetSmallThumbnailUrl(string profileImageUrl)
	{
		return GetThumbnailUrl(profileImageUrl, "_SThumb");
	}

	internal static string ValidatedUrl(object value)
	{
		string text = value.ToString();
		try
		{
			new Uri(text);
			if (!SPUrlUtility.IsProtocolAllowed(text))
			{
				throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs7"));
			}
			if (text.IndexOf("://") < 0)
			{
				text = text.Replace(":/", "://");
			}
		}
		catch (UriFormatException e)
		{
			throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs8"), e);
		}
		return text;
	}

	private static string ValidatedEmail(object value)
	{
		try
		{
			if (value.ToString().IndexOf("@") <= 0 || value.ToString().Length < 3)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs10"));
			}
			return (string)value;
		}
		catch
		{
			return null;
		}
	}

	private static string ValidatedPerson(object value, UserFormat userFormat, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		bool flag = false;
		string accountName = value.ToString();
		accountName = EnsureWindowsLegacyAndClaimsEquivalence(accountName);
		value = accountName;
		if (UserProfile.IsWindowsAccountName(accountName))
		{
			try
			{
				byte[] sidFromAccount = GetSidFromAccount(userProfileApplicationProxy, partitionID, accountName, isWindowsAccount: true);
				accountName = GetAccountFromSid(sidFromAccount);
				flag = true;
				UserProfileManager userProfileManager = new UserProfileManager(userProfileApplicationProxy, partitionID);
				UserProfile userProfile = userProfileManager.GetUserProfile(accountName);
				string text = (string)userProfile["AccountName"].Value;
				if (!accountName.Equals(text, StringComparison.OrdinalIgnoreCase))
				{
					value = text;
				}
			}
			catch
			{
			}
			if (!flag)
			{
				if (userFormat.Equals(UserFormat.NTAccountName) && accountName.IndexOf('\\') < 0)
				{
					throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs11"));
				}
				if (userFormat.Equals(UserFormat.UserPrincipalName) && accountName.IndexOf('@') < 0)
				{
					throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs12"));
				}
				throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs13"));
			}
		}
		return value.ToString();
	}

	internal static Privacy ValidatedPrivacy(Privacy privacyLevel)
	{
		Privacy privacy = GetPrivacy(privacyLevel);
		if (privacy == Privacy.NotSet)
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs14"));
		}
		return privacy;
	}

	internal static void ValidatedPrivacyArgument(Privacy privacyLevel)
	{
		if (GetPrivacy(privacyLevel) == Privacy.NotSet)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs15"));
		}
	}

	internal static Privacy GetPrivacy(Privacy privacyLevel)
	{
		switch (privacyLevel)
		{
		case Privacy.Public:
		case Privacy.Contacts:
		case Privacy.Organization:
		case Privacy.Manager:
		case Privacy.Private:
			return privacyLevel;
		default:
			return Privacy.NotSet;
		}
	}

	internal static bool IsActivityPublicByDefault(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions privacyOption, PrivacyPolicyManager policyManager)
	{
		if (policyManager.UserProfileApplicationProxy.GetMySitesPublicEnabled(policyManager.PartitionID))
		{
			return true;
		}
		PrivacyPolicyItem privacyPolicyItem = (PrivacyPolicyItem)policyManager[privacyOption switch
		{
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowPerson => PrivacyPolicyIdConstants.FollowPersonOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowContent => PrivacyPolicyIdConstants.FollowContentOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowTag => PrivacyPolicyIdConstants.FollowTagOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.TagItem => PrivacyPolicyIdConstants.TagItemOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.BirthdayCelebration => PrivacyPolicyIdConstants.BirthdayCelebrationOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.JobTitleChange => PrivacyPolicyIdConstants.JobTitleChangeOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.WorkplaceAnniversary => PrivacyPolicyIdConstants.WorkplaceAnniversaryOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.AskMeAboutUpdate => PrivacyPolicyIdConstants.AskMeAboutUpdateOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.NoteBoardPost => PrivacyPolicyIdConstants.NoteBoardPostOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.RatingItem => PrivacyPolicyIdConstants.RatingItemOnMySite, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.BlogPost => PrivacyPolicyIdConstants.BlogPostNotification, 
			Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.DiscussionPost => PrivacyPolicyIdConstants.DiscussionPostNotification, 
			_ => throw new ArgumentException("Invalid privacy option"), 
		}];
		return privacyPolicyItem.DefaultPrivacy == Privacy.Public;
	}

	internal static bool GetDefaultValueForPeoplePrivacyProperty(PrivacyPolicyManager policyManager)
	{
		if (policyManager.UserProfileApplicationProxy.GetMySitesPublicEnabled(policyManager.PartitionID))
		{
			return true;
		}
		PrivacyPolicyItem privacyPolicyItem = (PrivacyPolicyItem)policyManager[PrivacyPolicyIdConstants.MyColleaguesOnMySite];
		return privacyPolicyItem.DefaultPrivacy == Privacy.Public;
	}

	internal static Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions GetDefaultValueForActivityPrivacyProperty(PrivacyPolicyManager policyManager)
	{
		if (policyManager.UserProfileApplicationProxy.GetMySitesPublicEnabled(policyManager.PartitionID))
		{
			return Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.All;
		}
		Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions activitiesPrivacyOptions = Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.None;
		foreach (Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions value in Enum.GetValues(typeof(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions)))
		{
			if (value != Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.None && value != Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.All && IsActivityPublicByDefault(value, policyManager))
			{
				activitiesPrivacyOptions |= value;
			}
		}
		return activitiesPrivacyOptions;
	}

	internal static string GetMySitePortalLayoutsUrl(UserProfile userProfile, string relativeUrl)
	{
		return GetMySitePortalUrl(userProfile, relativeUrl, layouts: true);
	}

	internal static string GetMySitePortalUrl(UserProfile userProfile, string relativeUrl, bool layouts)
	{
		return GetMySitePortalUrl(userProfile.UserProfileManager.UserProfileApplicationProxy, userProfile.PartitionID, relativeUrl, layouts);
	}

	internal static string GetMySitePortalLayoutsUrl(SPServiceContext serviceContext, string relativeUrl)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetMySitePortalLayoutsUrl(proxy, partitionID, relativeUrl);
	}

	internal static string GetMySitePortalLayoutsUrl(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string relativeUrl)
	{
		return GetMySitePortalUrl(userProfileApplicationProxy, partitionID, relativeUrl, layouts: true);
	}

	internal static string GetMySitePortalUrl(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string relativeUrl, bool layouts)
	{
		string mySitePortalUrl = userProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
		if (string.IsNullOrEmpty(mySitePortalUrl))
		{
			return null;
		}
		return UrlUtility.EnsureTrailingSlash(mySitePortalUrl) + (layouts ? (SPUtility.ContextLayoutsFolder + "/") : "") + relativeUrl;
	}

	internal static bool IsUserSystemAccount(string accountName, SPWeb web, out SPUser userObj)
	{
		bool result = false;
		string strB = string.Empty;
		SPUser sPUser = web.AllUsers["SHAREPOINT\\system"];
		userObj = null;
		using (SPSite sPSite = new SPSite(sPUser.ParentWeb.Site.ID))
		{
			SPWebApplication webApplication = sPSite.WebApplication;
			strB = webApplication.ApplicationPool.ManagedAccount.Username;
		}
		if (string.Compare(accountName, strB, StringComparison.OrdinalIgnoreCase) == 0)
		{
			userObj = sPUser;
			result = true;
		}
		return result;
	}

	internal static bool IsRegionalOrLanguageProperty(string name)
	{
		switch (name)
		{
		case "SPS-MUILanguages":
		case "SPS-ContentLanguages":
		case "SPS-RegionalSettings-FollowWeb":
		case "SPS-Locale":
		case "SPS-CalendarType":
		case "SPS-AltCalendarType":
		case "SPS-WorkDays":
		case "SPS-FirstDayOfWeek":
		case "SPS-FirstWeekOfYear":
		case "SPS-WorkDayStartHour":
		case "SPS-WorkDayEndHour":
		case "SPS-AdjustHijriDays":
		case "SPS-ShowWeeks":
		case "SPS-Time24":
		case "SPS-TimeZone":
		case "SPS-RegionalSettings-Initialized":
			return true;
		default:
			return false;
		}
	}

	internal static string GetEditProfileUrl(SPServiceContext serviceContext, string sourceUrl = "", string section = "")
	{
		if (serviceContext == null)
		{
			ULS.SendTraceTag(2127120u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileGlobal.GetEditProfileUrl failed because the supplied service context was null.");
			return string.Empty;
		}
		SPUserSettingsProvider usp = null;
		if (SPContext.Current != null && SPContext.Current.Site != null)
		{
			SPWebApplication webApplication = SPContext.Current.Site.WebApplication;
			if (webApplication != null)
			{
				usp = webApplication.UserSettingsProvider;
			}
			if (string.IsNullOrEmpty(sourceUrl))
			{
				SPSite site = SPContext.Current.Site;
				sourceUrl = site.MakeFullUrl(HttpContext.Current.Request.RawUrl.ToString());
				sourceUrl = SPHttpUtility.HtmlEncode(DeltaPage.RemoveDeltaQueryParameters(sourceUrl));
			}
		}
		string mySitePortalLayoutsUrl = GetMySitePortalLayoutsUrl(serviceContext, "EditProfile.aspx");
		return GetEditProfileUrl(mySitePortalLayoutsUrl, usp, sourceUrl, section);
	}

	internal static string GetEditProfileUrl(UserProfile profile, SPUserSettingsProvider usp, string sourceUrl = "", string section = "")
	{
		if (profile == null)
		{
			ULS.SendTraceTag(2127121u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileGlobal.GetEditProfileUrl failed because the supplied profile was null.");
			return string.Empty;
		}
		string mySitePortalLayoutsUrl = GetMySitePortalLayoutsUrl(profile, "EditProfile.aspx");
		return GetEditProfileUrl(mySitePortalLayoutsUrl, usp, sourceUrl, section);
	}

	private static string GetEditProfileUrl(string baseUrl, SPUserSettingsProvider usp, string sourceUrl, string section)
	{
		if (string.IsNullOrEmpty(baseUrl))
		{
			return string.Empty;
		}
		if (!string.IsNullOrEmpty(section))
		{
			baseUrl = UrlUtility.SafeAppendQueryStringParameter(baseUrl, "Section", section);
		}
		if (usp != null)
		{
			baseUrl = UrlUtility.SafeAppendQueryStringParameter(baseUrl, "UserSettingsProvider", usp.ProviderIdentifier.ToString());
			if (!string.IsNullOrEmpty(sourceUrl))
			{
				baseUrl = UrlUtility.SafeAppendQueryStringParameter(baseUrl, "ReturnUrl", sourceUrl);
			}
		}
		return baseUrl;
	}

	internal static PrivacyPolicy ValidatedPrivacyPolicy(PrivacyPolicy privacyPolicy)
	{
		if (!Enum.IsDefined(typeof(PrivacyPolicy), privacyPolicy))
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs16"));
		}
		return privacyPolicy;
	}

	private static SPTimeZone ValidatedTimeZone(object value)
	{
		SPTimeZone sPTimeZone = value as SPTimeZone;
		if (sPTimeZone == null)
		{
			if (!(value is string s) || !int.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var result))
			{
				if (value is int)
				{
					result = (int)value;
				}
				else
				{
					if (!(value is ushort))
					{
						throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_InvalidTimeZone"));
					}
					result = (ushort)value;
				}
			}
			foreach (SPTimeZone globalTimeZone in SPRegionalSettings.GlobalTimeZones)
			{
				if (globalTimeZone.ID == result)
				{
					sPTimeZone = globalTimeZone;
					break;
				}
			}
			if (sPTimeZone == null)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_InvalidTimeZone"));
			}
		}
		return sPTimeZone;
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	private static Guid? ValidatedTaxonomicValue(CoreProperty prop, object value)
	{
		string text = (string)value;
		if (!string.IsNullOrEmpty(text))
		{
			value = null;
			TermSet termSet = prop.TermSet;
			TaxonomySession taxonomySession = prop.UserProfileApplicationProxy.GetTaxonomySession(prop.PartitionID);
			if (termSet == null && taxonomySession.DefaultKeywordsTermStore != null)
			{
				termSet = taxonomySession.DefaultKeywordsTermStore.KeywordsTermSet;
			}
			if (termSet != null)
			{
				TermCollection terms = termSet.GetTerms(text, trimUnavailable: true);
				if (terms.Count == 0)
				{
					if (!termSet.IsOpenForTermCreation)
					{
						throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs25"));
					}
					Term term = termSet.CreateTerm(text, prop.UserProfileApplicationProxy.InstalledDefaultLanguage);
					if (term != null)
					{
						term.TermStore.CommitAll();
						value = term.Id;
					}
				}
				else
				{
					value = terms[0].Id;
				}
			}
		}
		else
		{
			value = null;
		}
		if (value != null && !(value is Guid))
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs45"));
		}
		return (Guid?)value;
	}

	private static bool ValidatedBool(object value)
	{
		if (value is int)
		{
			value = (int)value != 0;
		}
		else if (value is string)
		{
			try
			{
				value = bool.Parse((string)value);
			}
			catch (FormatException e)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs17"), e);
			}
		}
		else if (!(value is bool))
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs18"));
		}
		return (bool)value;
	}

	private static object ValidatedCalendarType(object value)
	{
		object result = value;
		bool flag = false;
		Exception ex = null;
		try
		{
			short num = (short)value;
			if (Enum.IsDefined(typeof(SPCalendarType), num))
			{
				if (num == 0)
				{
					result = (short)1;
					ULS.SendTraceTag(4748807u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "\"None\" option is encountered when validating calendar type and is automatically converted into default \"Gregorian\" option.");
				}
			}
			else
			{
				flag = true;
			}
		}
		catch (Exception ex2)
		{
			flag = true;
			ex = ex2;
		}
		if (flag)
		{
			string text = StringResourceManager.GetString("Exception_UserProfileGlobal_InvalidCalendarType");
			ULS.SendTraceTag(4748808u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error while trying to validate calendar type value. {0}. Exception: {1}.", text, ex);
		}
		return result;
	}

	private static Guid ValidatedGuid(object value)
	{
		if (value is string)
		{
			try
			{
				value = new Guid((string)value);
			}
			catch (FormatException e)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs19"), e);
			}
		}
		else if (!(value is Guid))
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs20"));
		}
		return (Guid)value;
	}

	private static string ValidatedPersonalSite(object value)
	{
		if (!(value is string))
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs21"));
		}
		string text = (string)value;
		if (text == "SPSSITEERROR" || text == null || text.Length == 0)
		{
			return text;
		}
		if (!text.StartsWith("/") && text.LastIndexOf("/") > 1)
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs22"));
		}
		return Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text);
	}

	internal static string ValidatedString(ProfileSubtypeProperty prop, object value, int iMaxLen)
	{
		string text = value as string;
		if (!(value is string))
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs23"));
		}
		if (text != null && text.Length > iMaxLen)
		{
			throw new PropertyInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs24"), new object[1] { prop.Name }));
		}
		return text;
	}

	private static object ValidatedNumber(object value, string type, CultureInfo ci)
	{
		try
		{
			if (type.Equals("int", StringComparison.OrdinalIgnoreCase))
			{
				if (!(value is int))
				{
					value = int.Parse(value.ToString(), NumberStyles.Integer | NumberStyles.AllowTrailingSign | NumberStyles.AllowThousands, ci);
				}
			}
			else if (type.Equals("bigint", StringComparison.OrdinalIgnoreCase))
			{
				if (!(value is long))
				{
					value = long.Parse(value.ToString(), NumberStyles.Integer | NumberStyles.AllowTrailingSign | NumberStyles.AllowThousands, ci);
				}
			}
			else
			{
				if (!type.Equals("float", StringComparison.OrdinalIgnoreCase))
				{
					throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs26"));
				}
				if (!(value is double))
				{
					value = double.Parse(value.ToString(), NumberStyles.Number | NumberStyles.AllowExponent, ci);
				}
			}
		}
		catch (OverflowException e)
		{
			throw new PropertyInvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs27"), new object[1] { type }), e);
		}
		catch (FormatException e2)
		{
			throw new PropertyInvalidFormatException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs28"), new object[1] { type }), e2);
		}
		return value;
	}

	private static DateTime ValidatedDate(object value, PropertyDataType propDataType, Microsoft.Office.Server.SiteContext si)
	{
		string text = value as string;
		byte[] array = value as byte[];
		if (text == null && array != null)
		{
			try
			{
				ASCIIEncoding aSCIIEncoding = new ASCIIEncoding();
				text = aSCIIEncoding.GetString(array);
			}
			catch (Exception e)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs29"), e);
			}
		}
		DateTime result;
		if (text != null)
		{
			try
			{
				if (!DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out result) && !DateTime.TryParseExact(text, "yyyyMMddHHmmss.0Z", DateTimeFormatInfo.InvariantInfo, DateTimeStyles.None, out result) && !DateTime.TryParseExact(text, "yyMMddHHmmssZ", DateTimeFormatInfo.InvariantInfo, DateTimeStyles.None, out result))
				{
					long ticks = (long)value;
					result = new DateTime(ticks);
				}
			}
			catch (Exception e2)
			{
				throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs29"), e2);
			}
		}
		else
		{
			try
			{
				result = (DateTime)value;
			}
			catch (Exception)
			{
				try
				{
					result = new DateTime((long)value);
				}
				catch (Exception e3)
				{
					throw new PropertyInvalidFormatException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs29"), e3);
				}
			}
		}
		if (result.Year < 1753 || result.Year > 9999)
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs31"));
		}
		if (propDataType.Name.Equals("date", StringComparison.OrdinalIgnoreCase) || propDataType.Name.Equals("datenoyear", StringComparison.OrdinalIgnoreCase))
		{
			result = result.Date;
		}
		return result;
	}

	internal static string GetMappedPropertyValue(ResultPropertyCollection propCol, PropertyMapCollection pmc, string propName, string defaultMapping)
	{
		PropertyMap propertyMap = pmc[propName];
		string propName2 = ((propertyMap != null) ? propertyMap.DataSourcePropertyName : defaultMapping);
		return Microsoft.Office.Server.UserProfiles.DS.GetProp(propCol, propName2);
	}

	internal static string GetMultiValueDelimitedStringDisplay(Property prop, UserProfileValueCollection propValue)
	{
		StringBuilder stringBuilder = new StringBuilder(2048);
		if (propValue != null && propValue.Count > 0)
		{
			stringBuilder.Append(propValue[0]);
			if (propValue.Count > 1)
			{
				for (int i = 1; i < propValue.Count; i = checked(i + 1))
				{
					stringBuilder.Append(';');
					stringBuilder.Append(propValue[i]);
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static string GetPrivacyLocalizedString(Privacy privacy)
	{
		return GetPrivacyLocalizedString(privacy, Privacy.NotSet);
	}

	internal static string GetPrivacyLocalizedString(Privacy privacy, Privacy defaultPrivacy)
	{
		string empty = string.Empty;
		switch (privacy)
		{
		case Privacy.Private:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Private_Text");
		case Privacy.Public:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Public_Text");
		case Privacy.Contacts:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Contacts_Text");
		case Privacy.Organization:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Org_Text");
		case Privacy.Manager:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Manager_Text");
		case Privacy.NotSet:
			return StringResourceManager.GetString("ProfileAdmin_MgrProfileProperty_Privacy_NotSet_Text");
		default:
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string format = StringResourceManager.GetString("Exception_UserProfileGlobal_cs33");
			object[] array = new object[1];
			int num = (int)privacy;
			array[0] = num.ToString(CultureInfo.InvariantCulture);
			throw new InvalidValueException(string.Format(invariantCulture, format, array));
		}
		}
	}

	internal static string GetPublicOrPrivateLocalizedString(Privacy privacy)
	{
		string empty = string.Empty;
		switch (privacy)
		{
		case Privacy.Contacts:
		case Privacy.Organization:
		case Privacy.Manager:
		case Privacy.Private:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Private_Text");
		case Privacy.Public:
			return StringResourceManager.GetString("MyPage_PrivacyLevel_Public_Text");
		case Privacy.NotSet:
			return StringResourceManager.GetString("ProfileAdmin_MgrProfileProperty_Privacy_NotSet_Text");
		default:
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string format = StringResourceManager.GetString("Exception_UserProfileGlobal_cs33");
			object[] array = new object[1];
			int num = (int)privacy;
			array[0] = num.ToString(CultureInfo.InvariantCulture);
			throw new InvalidValueException(string.Format(invariantCulture, format, array));
		}
		}
	}

	internal static string GetPublicOrPrivateAsString(Privacy privacy)
	{
		if (privacy == Privacy.Public)
		{
			return 1.ToString(CultureInfo.InvariantCulture);
		}
		return 16.ToString(CultureInfo.InvariantCulture);
	}

	internal static string GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy policy)
	{
		switch (policy)
		{
		case PrivacyPolicy.Mandatory:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_Mandatory_Text");
		case PrivacyPolicy.OptIn:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_OptIn_Text");
		case PrivacyPolicy.OptOut:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_OptOut_Text");
		case PrivacyPolicy.Disabled:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_Disabled_Text");
		default:
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string format = StringResourceManager.GetString("Exception_UserProfileGlobal_cs34");
			object[] array = new object[1];
			int num = (int)policy;
			array[0] = num.ToString(CultureInfo.InvariantCulture);
			throw new InvalidValueException(string.Format(invariantCulture, format, array));
		}
		}
	}

	internal static string GetPrivacyPolicyLocalizedStringNonProperty(PrivacyPolicy policy)
	{
		switch (policy)
		{
		case PrivacyPolicy.Mandatory:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_Enabled_Text");
		case PrivacyPolicy.Disabled:
			return StringResourceManager.GetString("ProfileAdmin_EditProperty_Policy_Disabled_Text");
		default:
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string format = StringResourceManager.GetString("Exception_UserProfileGlobal_cs34");
			object[] array = new object[1];
			int num = (int)policy;
			array[0] = num.ToString(CultureInfo.InvariantCulture);
			throw new InvalidValueException(string.Format(invariantCulture, format, array));
		}
		}
	}

	internal static void AddFollowedCountToThreadContext(Microsoft.Office.Server.FeedCache.FeedCacheEntityType entityType, int count)
	{
		object obj = SPThreadContext.Get("THREADCONTEXT_FollowedCounts");
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> list = obj as List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>;
		if (list == null)
		{
			list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>();
			SPThreadContext.Set("THREADCONTEXT_FollowedCounts", list);
		}
		list.RemoveAll((Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair pair) => pair.EntityType == entityType);
		list.Add(new Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair(entityType, count));
	}

	internal static List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> GetFollowedCountsFromThreadContext()
	{
		object obj = SPThreadContext.Get("THREADCONTEXT_FollowedCounts");
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> list = obj as List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>;
		if (list == null)
		{
			list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>();
		}
		return list;
	}

	internal static bool TryCreateMailAddress(string address, out MailAddress mailAddress)
	{
		mailAddress = null;
		if (string.IsNullOrEmpty(address))
		{
			return false;
		}
		try
		{
			mailAddress = new MailAddress(address);
		}
		catch (FormatException)
		{
		}
		return mailAddress != null;
	}

	internal static bool IsWindowsAuth()
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			return current.User.Identity is WindowsIdentity;
		}
		if (Thread.CurrentPrincipal.Identity is IClaimsIdentity)
		{
			return false;
		}
		return true;
	}

	internal static bool IsClaimsAuth()
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			return current.User.Identity is IClaimsIdentity;
		}
		if (Thread.CurrentPrincipal.Identity is IClaimsIdentity)
		{
			return true;
		}
		return false;
	}

	internal static string EnsureWindowsLegacyAndClaimsEquivalence(string accountName)
	{
		if (SPClaimProviderManager.IsEncodedClaim(accountName))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accountName);
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			if (issuerType == SPOriginalIssuerType.Windows)
			{
				try
				{
					NTAccount nTAccountFromClaim = SPActiveDirectoryClaimProvider.GetNTAccountFromClaim(sPClaim);
					if (nTAccountFromClaim != null)
					{
						return nTAccountFromClaim.Value;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1731277623u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "Could not get NTAccount for Windows Claim '{0}' : Exception {1}", accountName, ex);
				}
			}
		}
		return accountName;
	}

	internal static void GetMigratedAccountNames(ref string oldAccountName, ref string newAccountName)
	{
		if (string.IsNullOrEmpty(oldAccountName))
		{
			throw new ArgumentNullException("oldAccountName");
		}
		if (string.IsNullOrEmpty(newAccountName))
		{
			throw new ArgumentNullException("newAccountName");
		}
		oldAccountName = EnsureWindowsLegacyAndClaimsEquivalence(oldAccountName);
		newAccountName = EnsureWindowsLegacyAndClaimsEquivalence(newAccountName);
	}

	internal static string GetAllUsersLoginName(SPWeb web)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileUtils.GetAllUsersLoginName(web);
	}

	internal static string GetEveryoneInMyOrgLoginName(SPWeb web)
	{
		return Microsoft.Office.Server.UserProfiles.UserProfileUtils.GetEveryoneInMyOrgLoginName(web);
	}

	[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.ControlPrincipal)]
	internal static string GetCurrentUserName()
	{
		string text = string.Empty;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			SPUtility.EnsureAuthentication(SPControl.GetContextWeb(current));
			text = current.User.Identity.Name;
			if (!current.User.Identity.IsAuthenticated)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs35"));
			}
		}
		if (text == null || text.Trim().Length == 0)
		{
			text = Thread.CurrentPrincipal.Identity.Name.ToLower(CultureInfo.InvariantCulture);
		}
		if (text == null || text.Trim().Length == 0)
		{
			text = WindowsIdentity.GetCurrent().Name.ToLower(CultureInfo.InvariantCulture);
		}
		if (!IsWindowsAuth())
		{
			if (!IsClaimsAuth())
			{
				text = SPUtility.FormatAccountName(text);
			}
			else
			{
				if (!SPClaimProviderManager.IsEncodedClaim(text))
				{
					text = SPUtility.FormatAccountName(ClaimsProviderConstants.strClaimsAuthMembershipProviderName, text);
				}
				text = EnsureWindowsLegacyAndClaimsEquivalence(text);
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs36"));
		}
		return text;
	}

	internal static UserProfile GetCurrentUser(UserProfileManager profileManager)
	{
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(profileManager.UserProfileApplicationProxy, profileManager.PartitionID);
			return profileLoader.GetUserProfile(bCreateIfNotExist: false);
		}
		catch (UserNotFoundException)
		{
			return null;
		}
	}

	internal static byte[] GetSidFromAccount(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID, string strAccountName, bool isWindowsAccount)
	{
		if (isWindowsAccount)
		{
			ProfilePropertyManager profilePropertyManager = ProfilePropertyManager.Get(proxy, partitionID);
			CoreProperty propertyByName = profilePropertyManager.GetCoreProperties().GetPropertyByName("AccountName");
			int length = propertyByName.Length;
			return GetSidFromAccount(strAccountName, length);
		}
		using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSiteSubscriptionId(partitionID), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
		{
			return GetSidFromNonWindowsAccount(strAccountName);
		}
	}

	internal static byte[] GetSidFromNonWindowsAccount(string accountName)
	{
		try
		{
			using (new SPADOperationsScope(includeUnlicencedUsers: true))
			{
				byte[] binaryUserId = SPUtility.GetBinaryUserId(accountName);
				if (binaryUserId.Length > 512)
				{
					throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs38"));
				}
				return binaryUserId;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930112362u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileGlobal.GetSidFromNonWindowsAccount failed for accountname: {0}, exception: {1}.", accountName, ex);
			throw;
		}
	}

	internal static string GetNonWindowsAccountFromSid(byte[] sid)
	{
		Exception ex = null;
		if (sid == null || sid.Length <= 0)
		{
			throw new ArgumentNullException("sid");
		}
		string text = SPUtility.TryGetStringFromBinaryUserId(sid, out ex);
		if (text == null)
		{
			return null;
		}
		if (!SPClaimProviderManager.IsEncodedClaim(text))
		{
			return null;
		}
		return text;
	}

	internal static byte[] GetSidFromAccount(string strAccountName, int nMaxLengh)
	{
		if (strAccountName.Length > nMaxLengh)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs38"));
		}
		return GetSidFromAccount(strAccountName);
	}

	internal static byte[] GetSidFromAccount(string strAccountName)
	{
		AdvApi.SID_NAME_USE sidUse = AdvApi.SID_NAME_USE.SidTypeUnknown;
		return GetSidFromAccount(strAccountName, new AdvApi.SID_NAME_USE[1] { AdvApi.SID_NAME_USE.SidTypeUser }, out sidUse);
	}

	internal static byte[] GetSidFromAccount(string strAccountName, AdvApi.SID_NAME_USE[] IntendedAccountType, out AdvApi.SID_NAME_USE sidUse)
	{
		StringBuilder referencedDomainName = null;
		int cbSid = 0;
		int cchReferencedDomainName = 0;
		sidUse = AdvApi.SID_NAME_USE.SidTypeUnknown;
		IntPtr intPtr = IntPtr.Zero;
		try
		{
			AdvApi.LookupAccountName(null, strAccountName, intPtr, ref cbSid, referencedDomainName, ref cchReferencedDomainName, out sidUse);
		}
		catch (Win32Exception ex)
		{
			if (ex.NativeErrorCode == 1332)
			{
				ULS.SendTraceTag(2453919u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileGlobal.GetSidFromAccount LookupAccountName failed: {0}.", ex);
				throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs39"), new object[1] { strAccountName }), ex);
			}
			throw;
		}
		if (cbSid == 0)
		{
			throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs39"), new object[1] { strAccountName }));
		}
		SecurityPermission securityPermission = new SecurityPermission(PermissionState.None);
		securityPermission.Flags = SecurityPermissionFlag.UnmanagedCode;
		securityPermission.Assert();
		try
		{
			intPtr = Marshal.AllocHGlobal(cbSid);
			referencedDomainName = new StringBuilder(cchReferencedDomainName);
			bool flag = AdvApi.LookupAccountName(null, strAccountName, intPtr, ref cbSid, referencedDomainName, ref cchReferencedDomainName, out sidUse);
			if (!flag || cbSid == 0)
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs40"));
			}
			if (IntendedAccountType != null)
			{
				flag = false;
				for (int i = 0; i < IntendedAccountType.Length; i = checked(i + 1))
				{
					if (sidUse == IntendedAccountType[i])
					{
						flag = true;
						break;
					}
				}
			}
			if (!flag)
			{
				throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs41"));
			}
			try
			{
				SecurityIdentifier securityIdentifier = new SecurityIdentifier(intPtr);
				byte[] array = new byte[securityIdentifier.BinaryLength];
				securityIdentifier.GetBinaryForm(array, 0);
				return array;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1936417653u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileGlobal.GetSidFromAccount failed despite success from LookupAccountName: {0}.", ex2);
				throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs39"), new object[1] { strAccountName }), ex2);
			}
		}
		catch (Win32Exception ex3)
		{
			if (ex3.NativeErrorCode == 1332)
			{
				ULS.SendTraceTag(2453920u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileGlobal.GetSidFromAccount LookupAccountName failed despite success from LookupAccountName: {0}.", ex3);
				throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileGlobal_cs39"), new object[1] { strAccountName }), ex3);
			}
			throw;
		}
		finally
		{
			Marshal.FreeHGlobal(intPtr);
			CodeAccessPermission.RevertAssert();
		}
	}

	internal static string GetAccountFromSid(byte[] bSid)
	{
		try
		{
			SecurityIdentifier securityIdentifier = new SecurityIdentifier(bSid, 0);
			NTAccount nTAccount = (NTAccount)securityIdentifier.Translate(typeof(NTAccount));
			return nTAccount.ToString();
		}
		catch (Exception e)
		{
			throw new UserNotFoundException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs42"), e);
		}
	}

	internal static byte[] GetSidBytesFromEncodedClaim(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			throw new ArgumentNullException("value");
		}
		if (!SPClaimProviderManager.IsEncodedClaim(value))
		{
			throw new ArgumentException(null, "value");
		}
		SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(value);
		string value2 = sPClaim.Value;
		if (string.IsNullOrEmpty(value2) || !value2.StartsWith("s-", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentOutOfRangeException("value");
		}
		byte[] array = null;
		SecurityIdentifier securityIdentifier = new SecurityIdentifier(value2);
		array = new byte[securityIdentifier.BinaryLength];
		securityIdentifier.GetBinaryForm(array, 0);
		return array;
	}

	internal static SPList LoadPictureLibrary(SPWeb rootWeb, ProfileType profileType)
	{
		SPList sPList = null;
		string text = GetImportPhotoListUrl(profileType);
		string serverRelativeUrl = rootWeb.ServerRelativeUrl;
		if (!string.IsNullOrEmpty(serverRelativeUrl))
		{
			text = ((serverRelativeUrl[checked(serverRelativeUrl.Length - 1)] != '/') ? string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2] { serverRelativeUrl, text }) : (serverRelativeUrl + text));
		}
		try
		{
			sPList = rootWeb.GetList(text);
		}
		catch (FileNotFoundException)
		{
		}
		if (sPList == null || sPList.BaseTemplate != SPListTemplateType.PictureLibrary)
		{
			string format = StringResourceManager.GetString("Powershell_MovePictures_PictureLibNotFound_Text");
			format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
			throw new FileNotFoundException(format);
		}
		return sPList;
	}

	internal static Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle GetOrCreatePictureFolder(string mySiteHostUrl, ProfileType profileType, bool createIfNotFound, bool forFeedAttachment = false)
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		if (forFeedAttachment)
		{
			profileType = ProfileType.User;
		}
		try
		{
			sPSite = new SPSite(mySiteHostUrl);
			sPWeb = sPSite.RootWeb;
			string folderName = GetImportPhotoFolderName(sPWeb.Locale, forFeedAttachment);
			SPList picLib = LoadPictureLibrary(sPWeb, profileType);
			if (picLib.ParentWeb != sPWeb)
			{
				if (sPSite != picLib.ParentWeb.Site)
				{
					sPSite.Close();
				}
				sPWeb.Close();
				sPWeb = picLib.ParentWeb;
				sPSite = sPWeb.Site;
			}
			SPFolder folder = null;
			try
			{
				if (!string.IsNullOrEmpty(folderName))
				{
					folder = picLib.RootFolder.SubFolders[folderName];
				}
				else
				{
					folder = picLib.RootFolder;
				}
			}
			catch (ArgumentException)
			{
				if (createIfNotFound)
				{
					try
					{
						Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(sPWeb, delegate
						{
							folder = picLib.RootFolder.SubFolders.Add(folderName);
							if (forFeedAttachment)
							{
								folder.Item.BreakRoleInheritance(copyRoleAssignments: false);
							}
						});
					}
					catch (Exception)
					{
					}
				}
			}
			if (folder == null)
			{
				string message = StringResourceManager.GetString("Powershell_MovePictures_PictureDirNotFound_Text");
				throw new DirectoryNotFoundException(message);
			}
			sPSite = null;
			sPWeb = null;
			return new Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle(folder);
		}
		finally
		{
			sPSite?.Close();
			sPWeb?.Close();
		}
	}

	internal static bool ShouldUseEnhancedBrowserCachingForUserPhotos(SPWebApplication webApp)
	{
		if (null == webApp)
		{
			throw new ArgumentNullException("webApp");
		}
		bool result = true;
		string value = webApp.Properties["DisableEnhancedBrowserCachingForUserPhotos"] as string;
		if (!string.IsNullOrEmpty(value))
		{
			bool result2 = false;
			if (bool.TryParse(value, out result2))
			{
				result = !result2;
			}
		}
		return result;
	}

	internal static string GetValidatedPictureUrlWithParameters(string pictureUrl, string pictureTimestamp, int picturePlaceholderState)
	{
		if (!UseEnhancedBrowserCachingForUserPhotos)
		{
			return pictureUrl;
		}
		string result = string.Empty;
		if (picturePlaceholderState != 1 && !string.IsNullOrEmpty(pictureUrl))
		{
			result = (string.IsNullOrEmpty(pictureTimestamp) ? pictureUrl : UrlUtility.SafeAppendQueryStringParameter(pictureUrl, "t", pictureTimestamp));
		}
		return result;
	}

	internal static string GetCurrentTimestampQueryParameter()
	{
		return GetCurrentTimestamp().ToString(CultureInfo.InvariantCulture);
	}

	internal static bool IsTimestampQueryParameterRecent(string timestamp)
	{
		if (long.TryParse(timestamp, out var result))
		{
			long currentTimestamp = GetCurrentTimestamp();
			if (checked(result + 60) >= currentTimestamp)
			{
				return true;
			}
		}
		return false;
	}

	private static long GetCurrentTimestamp()
	{
		return DateTime.UtcNow.Ticks / 10000000;
	}

	internal static string GetPhotoUploadDialogScript()
	{
		string strUrl = SPContext.Current.Site.Url + "/" + SPUtility.ContextLayoutsFolder + "/changephoto.aspx";
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "IsDlg", "1");
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("if (window.event) window.event.returnValue = false;");
		stringBuilder.Append("var photoUploadDialog = window.open('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(strUrl));
		stringBuilder.Append("', '', 'menubar=0,resizable=0,scrollbars=1,toolbar=0,width=600,height=400');");
		if (UseEnhancedBrowserCachingForUserPhotos)
		{
			stringBuilder.Append("var timer = setInterval(function () {");
			stringBuilder.Append("if (photoUploadDialog.closed) {");
			stringBuilder.Append("clearInterval(timer);");
			stringBuilder.Append("var images = document.querySelectorAll('img.ms-profile-image, img.ms-profile-imagePreview');");
			stringBuilder.Append("for (var i = 0; i < images.length; i++) {");
			stringBuilder.Append("var newUrl = new URI(images[i].src);");
			stringBuilder.Append("newUrl.setQueryParameter('rand', Math.random().toString());");
			stringBuilder.Append("images[i].src = newUrl.getString();");
			stringBuilder.Append("}");
			stringBuilder.Append("}");
			stringBuilder.Append("}, 500);");
		}
		return stringBuilder.ToString();
	}

	internal static bool IsUrlOnSameHostAndPort(string url)
	{
		bool result = true;
		Uri result2 = null;
		if (Uri.TryCreate(url, UriKind.Absolute, out result2))
		{
			int num = Uri.Compare(result2, SPAlternateUrl.ContextUri, UriComponents.HostAndPort, UriFormat.UriEscaped, StringComparison.OrdinalIgnoreCase);
			result = 0 == num;
		}
		return result;
	}

	internal static string GetCrossDomainUserPhotoUrl(string accountName, UserPhotoSize size, string pictureUrl)
	{
		string strValue = "M";
		switch (size)
		{
		case UserPhotoSize.Small:
			strValue = "S";
			break;
		case UserPhotoSize.Large:
			strValue = "L";
			break;
		}
		string strUrl = SPContext.Current.Web.Url + "/" + SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "userphoto.aspx");
		if (!string.IsNullOrEmpty(accountName))
		{
			strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "accountname", accountName);
		}
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "size", strValue);
		if (!string.IsNullOrEmpty(pictureUrl))
		{
			strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "url", pictureUrl);
			if (UseEnhancedBrowserCachingForUserPhotos)
			{
				try
				{
					NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(new Uri(pictureUrl).Query);
					string text = nameValueCollection["t"];
					if (!string.IsNullOrEmpty(text))
					{
						strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "t", text);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2757441u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetCrossDomainUserPhotoUrl: pictureURL ({0}) could not be parsed: {1}", pictureUrl, ex.ToString());
				}
			}
		}
		return strUrl;
	}

	internal static string GetImportPhotoFilename(ProfileManagerBase profileManager, long recordId)
	{
		return profileManager.PartitionID.ToString() + "_" + recordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + ".jpg";
	}

	internal static string GetImportPhotoListUrl(ProfileType profileType)
	{
		return profileType switch
		{
			ProfileType.User => "User Photos", 
			ProfileType.Organization => "Organization Logos", 
			_ => throw new NotImplementedException(), 
		};
	}

	internal static string GetImportPhotoFolderName(CultureInfo ci, bool forFeedAttachment = false)
	{
		return StringResourceManager.GetStringWithCultureInfo(forFeedAttachment ? "UserProfile_FeedAttachments_FolderName" : "UserProfile_UploadPicture_FolderName", ci);
	}

	internal static void SaveImportedPictureToLibrary(UserProfileManager userProfileManager, long recordId, byte[] binaryPicture)
	{
		if (binaryPicture == null || binaryPicture.Length == 0)
		{
			return;
		}
		string importPhotoFilename = GetImportPhotoFilename(userProfileManager, recordId);
		try
		{
			using Microsoft.Office.Server.UserProfiles.SafeSPFolderHandle safeSPFolderHandle = GetOrCreatePictureFolder(userProfileManager.MySiteHostUrl, ProfileType.User, createIfNotFound: true);
			using MemoryStream stream = new MemoryStream(binaryPicture);
			using Bitmap bitmap = new Bitmap(stream, useIcm: true);
			using MemoryStream memoryStream = new MemoryStream();
			bitmap.Save(memoryStream, bitmap.RawFormat);
			memoryStream.Position = 0L;
			safeSPFolderHandle.Folder.Files.Add(importPhotoFilename, memoryStream, overwrite: true);
		}
		catch (Exception ex)
		{
			string format = StringResourceManager.GetString("Powershell_MovePictures_GenericError_Text");
			format = string.Format(CultureInfo.InvariantCulture, format, new object[2]
			{
				importPhotoFilename,
				recordId.ToString(CultureInfo.InvariantCulture.NumberFormat)
			});
			ULS.SendTraceTag(1664966u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SavePictureToLibrary: " + format + ex.ToString());
		}
	}

	internal static bool IsPictureImportEnabled(SPFile file)
	{
		SPSite site = file.Web.Site;
		if (!site.WebApplication.UserPhotoImportEnabled)
		{
			return false;
		}
		string value = file.GetProperty("ExternalEcpPhotoUrl") as string;
		string value2 = file.GetProperty("UserMSOnline") as string;
		bool flag = !string.IsNullOrEmpty(value);
		bool userPhotoOnlineImportEnabled = site.WebApplication.UserPhotoOnlineImportEnabled;
		if (!bool.TryParse(value2, out var result))
		{
			result = false;
		}
		bool flag2 = result && !userPhotoOnlineImportEnabled;
		if (flag)
		{
			return !flag2;
		}
		return false;
	}

	internal static void ValidateAppCanRead()
	{
		if (!Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Read))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs54"));
		}
	}

	internal static void ValidateAppCanWrite()
	{
		if (!Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Write))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs55"));
		}
	}

	internal static void ValidateAppCanManage()
	{
		if (!Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Manage))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs55"));
		}
	}

	internal static bool IsProfilePropertyException(Exception ex)
	{
		if (ex == null)
		{
			return false;
		}
		if (!(ex is Microsoft.Office.Server.Security.PropertyEmptyException) && !(ex is PropertyInUseException) && !(ex is PropertyInvalidFormatException) && !(ex is PropertyInvalidValueException) && !(ex is PropertyIsPrivateException) && !(ex is PropertyIsSectionException) && !(ex is PropertyMappingNotDefinedException) && !(ex is PropertyNotDefinedException))
		{
			return ex is PropertyNotEditableException;
		}
		return true;
	}

	internal static bool IsSynchronizationPostProcessingOffPeakHoursEnabled()
	{
		return IsFlightEnabled(ExpFeatureId.ProfileSynchronizationPostProcessingOffPeakHoursEnabled);
	}

	internal static bool IsSPO_OffPeakHours(int durationHours)
	{
		bool flag = false;
		if (SPFarm.IsSPO)
		{
			DateTime value;
			DateTime value2;
			try
			{
				value = SPFarm.Local.InitializationSettings.GetValue<DateTime>("NetworkOffPeakStartTimeUtc");
				value2 = SPFarm.Local.InitializationSettings.GetValue<DateTime>("NetworkOffPeakEndTimeUtc");
			}
			catch
			{
				flag = true;
				ULS.SendTraceTag(6685340u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileGlobal::IsSPO_OffPeakHours returning ({0}) unable to obtain NetworkOffPeakStartTimeUtc or NetworkOffPeakEndTimeUtc, assuming we are not in SPO and don't have the Off Peak concept!", flag.ToString());
				return flag;
			}
			value2 = value2.AddHours(checked(-durationHours));
			DateTime utcNow = DateTime.UtcNow;
			if (!(value.TimeOfDay == value2.TimeOfDay))
			{
				flag = ((value.TimeOfDay > value2.TimeOfDay) ? ((utcNow.TimeOfDay >= value.TimeOfDay || utcNow.TimeOfDay < value2.TimeOfDay) ? true : false) : ((utcNow.TimeOfDay >= value.TimeOfDay && utcNow.TimeOfDay < value2.TimeOfDay) ? true : false));
			}
			else
			{
				flag = true;
				ULS.SendTraceTag(6685341u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileGlobal::IsSPO_OffPeakHours returning ({0}) for CurrentTime:({1}) StartOffPeak:({2}) EndOffPeak({3}). Start equals end for off peak window. ", flag.ToString(), utcNow.ToString(), value.ToString(), value2.ToString());
			}
			ULS.SendTraceTag(6685342u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileGlobal::IsSPO_OffPeakHours returning ({0}) for CurrentTime:({1}) StartOffPeak:({2}) EndOffPeak({3}).", flag.ToString(), utcNow.ToString(), value.ToString(), value2.ToString());
		}
		else
		{
			flag = true;
		}
		return flag;
	}

	internal static bool IsFlightEnabled(ExpFeatureId featureId, Guid partitionID = default(Guid))
	{
		bool result = false;
		try
		{
			int tickCount = Environment.TickCount;
			result = DarkDeploymentUtility.IsFeatureEnabled(featureId, null, partitionID);
			tickCount = checked(Environment.TickCount - tickCount);
			if (tickCount > 32)
			{
				ULS.SendTraceTag(6045987u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileGlobal::IsFlightEnabled: Checking {0} flight enabled status for partitionID {1} took {2}ms (which is more than the expected {3}ms).", featureId, partitionID, tickCount, 32);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6685343u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Check for {0} flight failed. Exception: {1}", featureId, ex);
		}
		return result;
	}

	public static T GetDataUsingCurrentHttpContextAsCache<T>(SPIisWebServiceApplicationProxy webServiceProxy, Func<T> dataGetter, string cacheKey) where T : class
	{
		string key = cacheKey + webServiceProxy.Id;
		if (HttpContext.Current != null && HttpContext.Current.Items[key] is T result)
		{
			return result;
		}
		T val = dataGetter();
		if (HttpContext.Current != null)
		{
			HttpContext.Current.Items[key] = val;
		}
		return val;
	}
}
