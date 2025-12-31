using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net.Mail;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal class MicrofeedEntityDictionary
{
	internal const MicroBlogEntityType pubfeedSocialDataStoreTypes = MicroBlogEntityType.Document | MicroBlogEntityType.Site | MicroBlogEntityType.Tag;

	internal const MicroBlogEntityType sitefeedSocialDataStoreTypes = MicroBlogEntityType.Tag;

	internal const MicroBlogEntityType consfeedSocialDataStoreTypes = MicroBlogEntityType.Document | MicroBlogEntityType.Site;

	private const string SHAREPOINT_SYSTEM_LOGIN = "SHAREPOINT\\system";

	private List<string> m_UnresolvedSids = new List<string>();

	private List<string> m_UnresolvedAccounts = new List<string>();

	private List<string> m_UnresolvedEmails = new List<string>();

	private List<Guid> m_UnresolvedGuids = new List<Guid>();

	private Dictionary<string, string> m_Map_AccountIdentifierToUniqueId = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

	private Dictionary<string, MicroBlogEntity> m_Map_UniqueIdToMbEntity = new Dictionary<string, MicroBlogEntity>();

	private MicroBlogEntity CurrentUser;

	private MicroBlogEntityType m_EnsureLoadedFromSocialDataStore;

	internal MicrofeedEntityDictionary(MicroBlogEntity mbCurrentUser)
	{
		CurrentUser = mbCurrentUser;
		SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType.Document | MicroBlogEntityType.Site | MicroBlogEntityType.Tag);
		if (!MicroBlogEntity.IsNullOrPlaceholder(CurrentUser))
		{
			Resolve(CurrentUser);
		}
		MicroBlogEntity microBlogEntity = new MicroBlogEntity(Microsoft.Office.Server.Microfeed.MicrofeedConstants.AnonymousEditorGuid, CurrentUser.PartitionID);
		microBlogEntity.AccountName = "SHAREPOINT\\writer";
		microBlogEntity.DisplayName = SPUtility.GetLocalizedString("$Resources:osrvcore,Microsoft_SharePoint_Microfeed_AnonymousEditor_DisplayName;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
		microBlogEntity.Identifier = MBUtilities.EntityIdentifier(microBlogEntity);
		microBlogEntity.Status = SPMicrofeedStatusCode.Success;
		microBlogEntity.CanFollow = false;
		Resolve(microBlogEntity);
	}

	internal void SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType types)
	{
		m_EnsureLoadedFromSocialDataStore = types;
	}

	internal void EnsureFollowingInfoLoaded(MicroBlogEntityType eType)
	{
		if ((m_EnsureLoadedFromSocialDataStore & eType) != MicroBlogEntityType.None && ((eType != MicroBlogEntityType.Site && eType != MicroBlogEntityType.Document) || MicroBlogEntity.HasPersistedPubfeed(CurrentUser)))
		{
			CurrentUser.EnsureFollowDataLoadedForEntityType(eType);
		}
	}

	internal static string DecodedClaimsProfileLookupName(string accountName)
	{
		SPOriginalIssuerType issuerType = SPOriginalIssuerType.Unknown;
		string result = DecodeClaimsAccountName(accountName, out issuerType);
		if (issuerType == SPOriginalIssuerType.Unknown || issuerType == SPOriginalIssuerType.Windows)
		{
			return result;
		}
		return accountName;
	}

	internal static string DecodeClaimsAccountName(string accountName)
	{
		SPOriginalIssuerType issuerType = SPOriginalIssuerType.Unknown;
		return DecodeClaimsAccountName(accountName, out issuerType);
	}

	internal static string DecodeClaimsAccountName(string accountName, out SPOriginalIssuerType issuerType)
	{
		issuerType = SPOriginalIssuerType.Unknown;
		if (SPClaimProviderManager.IsEncodedClaim(accountName))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accountName);
			issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			accountName = UserProfile.GetUserName(accountName);
		}
		return accountName;
	}

	internal static string ValidateAccountName(string accountName, MicroBlogEntity currentUser, out SPOriginalIssuerType isClaimsId)
	{
		accountName = DecodeClaimsAccountName(accountName, out isClaimsId);
		if (string.Compare(accountName, "SHAREPOINT\\system", StringComparison.OrdinalIgnoreCase) == 0)
		{
			using SPSite sPSite = new SPSite(currentUser.SiteID);
			SPWebApplication webApplication = sPSite.WebApplication;
			accountName = webApplication.ApplicationPool.ManagedAccount.Username;
		}
		else if (accountName.StartsWith("SHAREPOINT\\writer", StringComparison.OrdinalIgnoreCase))
		{
			accountName = "SHAREPOINT\\writer";
		}
		return accountName;
	}

	private MicroBlogEntity MBEntityFromDocGuids(Guid siteId, Guid webId, Guid docId, Guid partitionId)
	{
		EnsureFollowingInfoLoaded(MicroBlogEntityType.Document);
		MicroBlogEntity microBlogEntity = GetFromMapByUniqueID(MBUtilities.CreateUniqueID(siteId, webId, docId));
		if (microBlogEntity == null)
		{
			microBlogEntity = new MicroBlogEntity(siteId, webId, docId, partitionId, CurrentUser);
			AddToMap(microBlogEntity);
		}
		return microBlogEntity;
	}

	private MicroBlogEntity MBEntityFromSiteGuids(Guid siteId, Guid webId, Guid partitionId, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred, string webUrl = null, SPWeb web = null, string postIdHint = null)
	{
		EnsureFollowingInfoLoaded(MicroBlogEntityType.Site);
		string text = MBUtilities.CreateUniqueID(siteId, webId, siteId);
		MicroBlogEntity microBlogEntity = GetFromMapByUniqueID(text);
		if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
		{
			microBlogEntity = new MicroBlogEntity(siteId, webId, partitionId, CurrentUser);
			try
			{
				SetSiteEntityProperties(web, siteId, webId, text, webUrl, microBlogEntity, lookupNow);
				microBlogEntity.Status = SPMicrofeedStatusCode.Success;
				microBlogEntity.IsFollowedByMe = true;
			}
			catch (Exception ex)
			{
				if (!string.IsNullOrEmpty(webUrl))
				{
					microBlogEntity.PersonalURI = new Uri(webUrl);
				}
				else if (siteId != Guid.Empty)
				{
					microBlogEntity.PersonalURI = MBUtilities.GetUriAuthorityForSiteId(siteId, postIdHint, CurrentUser);
				}
				else
				{
					ULS.SendTraceTag(2380808u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Could not determine URI for site entity: {0}, {1}", siteId, webUrl);
				}
				microBlogEntity.Status = ((ex is UnauthorizedAccessException) ? SPMicrofeedStatusCode.InsufficientPermissions : SPMicrofeedStatusCode.ServerErrorSiteNotFound);
			}
			AddToMap(microBlogEntity);
		}
		return microBlogEntity;
	}

	private static void SetSiteEntityProperties(SPWeb web, Guid siteId, Guid webId, string entityUniqueId, string webUrl, MicroBlogEntity mbEntity, Microsoft.Office.Server.Microfeed.Lookup lookupNow)
	{
		if (web != null)
		{
			SetMBEntityPropertiesFromWeb(web, entityUniqueId, mbEntity);
		}
		else
		{
			if (lookupNow != Microsoft.Office.Server.Microfeed.Lookup.Immediate)
			{
				return;
			}
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			if (!string.IsNullOrEmpty(webUrl))
			{
				web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(webUrl, elevated: false);
				SetMBEntityPropertiesFromWeb(web, entityUniqueId, mbEntity);
			}
			else
			{
				web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(siteId, webId, elevated: false);
				SetMBEntityPropertiesFromWeb(web, entityUniqueId, mbEntity);
			}
		}
	}

	private static void SetMBEntityPropertiesFromWeb(SPWeb web, string entityUniqueId, MicroBlogEntity mbEntity)
	{
		Uri uri = MBUtilities.StringToUri(web.Url);
		if (mbEntity.SiteID == Guid.Empty)
		{
			Guid siteID = (mbEntity.UniqueID = web.Site.ID);
			mbEntity.SiteID = siteID;
		}
		if (mbEntity.WebID == Guid.Empty)
		{
			mbEntity.WebID = web.ID;
		}
		if (!mbEntity.WebTemplateId.HasValue)
		{
			mbEntity.WebTemplateId = web.WebTemplateId;
		}
		mbEntity.Identifier = MBUtilities.EntityIdentifier(mbEntity);
		mbEntity.EntityURI = uri;
		mbEntity.PersonalURI = uri;
		mbEntity.AccountName = entityUniqueId;
		mbEntity.Description = web.Description;
		mbEntity.DisplayName = web.Title;
		if (string.IsNullOrEmpty(mbEntity.DisplayName))
		{
			mbEntity.DisplayName = web.Name;
		}
	}

	private MicroBlogEntity MBEntityFromTagGuid(Guid uniqueID)
	{
		EnsureFollowingInfoLoaded(MicroBlogEntityType.Tag);
		MicroBlogEntity microBlogEntity = GetFromMapByUniqueID(uniqueID.ToString("N"));
		if (microBlogEntity == null)
		{
			microBlogEntity = new MicroBlogEntity(uniqueID, "", CurrentUser);
			AddToMap(microBlogEntity);
		}
		return microBlogEntity;
	}

	private MicroBlogEntity MBEntityFromUserGuid(Guid userGuid, SPServiceContext context = null, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred)
	{
		if (userGuid != CurrentUser.UniqueID)
		{
			EnsureFollowingInfoLoaded(MicroBlogEntityType.User);
		}
		MicroBlogEntity microBlogEntity = GetFromMapByUniqueID(userGuid.ToString("N"));
		if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity) && lookupNow != Microsoft.Office.Server.Microfeed.Lookup.Never)
		{
			if (IsMFEntityNullOrNotLookedUp(microBlogEntity) && !m_UnresolvedGuids.Contains(userGuid))
			{
				m_UnresolvedGuids.Add(userGuid);
			}
			if (lookupNow == Microsoft.Office.Server.Microfeed.Lookup.Immediate && LookupUserProfiles(context) > 0)
			{
				microBlogEntity = GetFromMapByUniqueID(userGuid.ToString("N"));
			}
			if (microBlogEntity == null)
			{
				microBlogEntity = new MicroBlogEntity(userGuid, CurrentUser.PartitionID, CurrentUser);
				AddToMap(microBlogEntity);
			}
		}
		return microBlogEntity;
	}

	private MicroBlogEntity MBEntityFromUserSid(string userSid, SPServiceContext context = null, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred)
	{
		if (userSid != CurrentUser.SID)
		{
			EnsureFollowingInfoLoaded(MicroBlogEntityType.User);
		}
		MicroBlogEntity microBlogEntity = GetFromMapByAccountName(userSid);
		if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity) && lookupNow != Microsoft.Office.Server.Microfeed.Lookup.Never)
		{
			if (IsMFEntityNullOrNotLookedUp(microBlogEntity))
			{
				if (!m_UnresolvedSids.Contains(userSid))
				{
					m_UnresolvedSids.Add(userSid);
				}
				if (lookupNow == Microsoft.Office.Server.Microfeed.Lookup.Immediate && LookupUserProfiles(context) > 0)
				{
					microBlogEntity = GetFromMapByAccountName(userSid);
				}
			}
			if (microBlogEntity == null)
			{
				microBlogEntity = new MicroBlogEntity(userSid, MicroBlogEntity.Placeholder.UserSid, CurrentUser.PartitionID, CurrentUser);
				AddToMap(microBlogEntity);
			}
		}
		return microBlogEntity;
	}

	private MicroBlogEntity MBEntityFromUserName(string accountName, SPServiceContext context = null, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred)
	{
		if (accountName != CurrentUser.AccountName)
		{
			EnsureFollowingInfoLoaded(MicroBlogEntityType.User);
		}
		SPOriginalIssuerType isClaimsId = SPOriginalIssuerType.Unknown;
		string text = ValidateAccountName(accountName, CurrentUser, out isClaimsId);
		UserFormat userFormat = UserFormat.NTAccountName;
		if (isClaimsId == SPOriginalIssuerType.Unknown && text.IndexOf('@') > 0)
		{
			try
			{
				MailAddress mailAddress = new MailAddress(accountName);
				text = mailAddress.Address;
				userFormat = UserFormat.UserPrincipalName;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(635233u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicrofeedEntityDictionary.MBEntityFromUserName( {0} ) contains @ but invalid email : Exception: {1}", accountName, ex.ToString());
			}
		}
		if (isClaimsId != SPOriginalIssuerType.Unknown && isClaimsId != SPOriginalIssuerType.Windows)
		{
			text = accountName;
		}
		MicroBlogEntity microBlogEntity = GetFromMapByAccountName(text);
		if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity) && lookupNow != Microsoft.Office.Server.Microfeed.Lookup.Never)
		{
			if (IsMFEntityNullOrNotLookedUp(microBlogEntity))
			{
				if (!m_UnresolvedAccounts.Contains(text))
				{
					m_UnresolvedAccounts.Add(text);
				}
				if (userFormat == UserFormat.UserPrincipalName && !m_UnresolvedEmails.Contains(text))
				{
					m_UnresolvedEmails.Add(text);
				}
			}
			if (lookupNow == Microsoft.Office.Server.Microfeed.Lookup.Immediate && LookupUserProfiles(context) > 0)
			{
				microBlogEntity = GetFromMapByAccountName(text);
			}
			if (microBlogEntity == null)
			{
				microBlogEntity = new MicroBlogEntity(text, MicroBlogEntity.Placeholder.UserAccount, CurrentUser.PartitionID, CurrentUser);
				AddToMap(microBlogEntity);
			}
		}
		return microBlogEntity;
	}

	private static bool IsMFEntityNullOrNotLookedUp(MicroBlogEntity mfeEntity)
	{
		if (mfeEntity == null)
		{
			return true;
		}
		return !mfeEntity.IsLookedUp;
	}

	internal int LookupUserProfiles(SPServiceContext context = null)
	{
		using (new SPMonitoredScope("MicrofeedEntityDictionary.LookupUserProfiles"))
		{
			if (context == null)
			{
				context = SPServiceContext.Current;
			}
			MBUtilities.Validate_ServiceContext(ref context, "GetUserProfile");
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
			if (userProfileManager == null)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
			}
			return checked(ResolveEmails(userProfileManager) + ResolveAccounts(userProfileManager) + ResolveGuids(userProfileManager) + ResolveSids(userProfileManager));
		}
	}

	private int ResolveAccounts(UserProfileManager profileManager)
	{
		int result = 0;
		if (m_UnresolvedAccounts.Count > 0)
		{
			using (new SPMonitoredScope("MicrofeedEntityDictionary.ResolveAccounts( " + m_UnresolvedAccounts.Count + " )"))
			{
				result = ResolveStrings(profileManager, ref m_UnresolvedAccounts, MicrofeedLookupUserProfile.ByAccountName);
				m_UnresolvedAccounts.Clear();
			}
		}
		return result;
	}

	private int ResolveEmails(UserProfileManager profileManager)
	{
		int result = 0;
		if (m_UnresolvedEmails.Count > 0)
		{
			using (new SPMonitoredScope("MicrofeedEntityDictionary.ResolveEmails( " + m_UnresolvedEmails.Count + " )"))
			{
				result = ResolveStrings(profileManager, ref m_UnresolvedEmails, MicrofeedLookupUserProfile.ByEmail);
				m_UnresolvedEmails.Clear();
			}
		}
		return result;
	}

	private int ResolveSids(UserProfileManager profileManager)
	{
		int result = 0;
		if (m_UnresolvedSids.Count > 0)
		{
			using (new SPMonitoredScope("MicrofeedEntityDictionary.ResolveSids( " + m_UnresolvedSids.Count + " )"))
			{
				result = ResolveStrings(profileManager, ref m_UnresolvedSids, MicrofeedLookupUserProfile.BySid);
				m_UnresolvedSids.Clear();
			}
		}
		return result;
	}

	private int ResolveStrings(UserProfileManager profileManager, ref List<string> stringsToLookup, MicrofeedLookupUserProfile lookupBy)
	{
		int result = 0;
		if (stringsToLookup.Count > 0)
		{
			using (new SPMonitoredScope("MicrofeedEntityDictionary.ResolveStrings( " + m_UnresolvedAccounts.Count + " )"))
			{
				List<Microsoft.Office.Server.UserProfiles.Cache.UserData> userData = MBUtilities.GetUserData(stringsToLookup, null, profileManager, lookupBy);
				result = BulkResolveProfiles(userData, Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext);
			}
		}
		return result;
	}

	private int ResolveGuids(UserProfileManager profileManager)
	{
		int result = 0;
		if (m_UnresolvedGuids.Count > 0)
		{
			using (new SPMonitoredScope("MicrofeedEntityDictionary.ResolveGuids( " + m_UnresolvedGuids.Count + " )"))
			{
				long lFailedCount = 0L;
				List<UserProfile> bulkUserProfiles = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(profileManager, m_UnresolvedGuids, includeNullsForUnresolvableUsers: true, ref lFailedCount);
				result = BulkResolveProfiles(bulkUserProfiles);
				m_UnresolvedGuids.Clear();
			}
		}
		return result;
	}

	internal int BulkResolveProfiles(List<Microsoft.Office.Server.UserProfiles.Cache.UserData> userDataCollection, SPServiceContext context)
	{
		int num = 0;
		if (userDataCollection == null)
		{
			return num;
		}
		if (context == null)
		{
			context = SPServiceContext.Current;
		}
		MBUtilities.Validate_ServiceContext(ref context, "BulkResolveProfiles");
		UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
		if (userProfileManager == null)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
		}
		string mySitePortalUrl = userProfileManager.UserProfileApplicationProxy.GetMySitePortalUrl(SPUrlZone.Default, userProfileManager.PartitionID);
		GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.Get(context);
		foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData item in userDataCollection)
		{
			if (item != null)
			{
				bool userIsSelf = CurrentUser.DecodedClaimsNameIs(DecodeClaimsAccountName(item.NTName));
				string text = globalPersonalSitesListSyncedListLoader.GetGlobalPersonalSiteUrlForUser(userIsSelf, item.NTName);
				if (string.IsNullOrWhiteSpace(text))
				{
					text = mySitePortalUrl;
				}
				Resolve(text, item);
				num = checked(num + 1);
			}
		}
		return num;
	}

	internal int BulkResolveProfiles(List<UserProfile> profiles)
	{
		int num = 0;
		foreach (UserProfile profile in profiles)
		{
			if (profile != null)
			{
				Resolve(profile);
				num = checked(num + 1);
			}
		}
		return num;
	}

	private MicroBlogEntity GetFromMapByUniqueID(string uniqueID)
	{
		if (m_Map_UniqueIdToMbEntity.ContainsKey(uniqueID))
		{
			return m_Map_UniqueIdToMbEntity[uniqueID];
		}
		return null;
	}

	private MicroBlogEntity GetFromMapByAccountName(string accountName)
	{
		if (m_Map_AccountIdentifierToUniqueId.ContainsKey(accountName))
		{
			return GetFromMapByUniqueID(m_Map_AccountIdentifierToUniqueId[accountName]);
		}
		return null;
	}

	private bool UpdateMapNeeded(MicroBlogEntity mbEntity)
	{
		MicroBlogEntity fromMapByAccountName = GetFromMapByAccountName(mbEntity.AccountName);
		if (MicroBlogEntity.IsNullOrPlaceholder(fromMapByAccountName))
		{
			return true;
		}
		if (!mbEntity.IsLookedUp)
		{
			return true;
		}
		if (!string.IsNullOrEmpty(mbEntity.AccountName) && !m_Map_AccountIdentifierToUniqueId.ContainsKey(mbEntity.AccountName))
		{
			return true;
		}
		if (!string.IsNullOrEmpty(mbEntity.Email) && !m_Map_AccountIdentifierToUniqueId.ContainsKey(mbEntity.Email))
		{
			return true;
		}
		if (mbEntity.UniqueID != Guid.Empty && !m_Map_AccountIdentifierToUniqueId.ContainsKey(mbEntity.UniqueID.ToString("N")))
		{
			return true;
		}
		if (mbEntity.SID != "1" && !m_Map_AccountIdentifierToUniqueId.ContainsKey(mbEntity.SID))
		{
			return true;
		}
		ULS.SendTraceTag(2450269u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicrofeedEntityDictionary.UpdateMapNeeded( Map is up to date for Entity {0} Status:{1} IsLookedUp:{2} )", fromMapByAccountName.AccountName, fromMapByAccountName.Status.ToString(), fromMapByAccountName.IsLookedUp.ToString());
		return false;
	}

	private void AddToMap(MicroBlogEntity mbEntity)
	{
		string accountName = mbEntity.AccountName;
		string sID = mbEntity.SID;
		string email = mbEntity.Email;
		string text = MBUtilities.CreateUniqueID(mbEntity);
		UpdateStringToGuidMap(accountName, text);
		UpdateStringToGuidMap(email, text);
		if (sID != "1")
		{
			UpdateStringToGuidMap(sID, text);
		}
		UpdateStringToGuidMap(text, text);
		if (m_Map_UniqueIdToMbEntity.ContainsKey(text))
		{
			m_Map_UniqueIdToMbEntity.Remove(text);
		}
		m_Map_UniqueIdToMbEntity.Add(text, mbEntity);
	}

	private void UpdateStringToGuidMap(string lookupString, string accountGuid)
	{
		if (string.IsNullOrWhiteSpace(lookupString))
		{
			return;
		}
		if (m_Map_AccountIdentifierToUniqueId.ContainsKey(lookupString))
		{
			string text = m_Map_AccountIdentifierToUniqueId[lookupString];
			if (text != accountGuid)
			{
				m_Map_UniqueIdToMbEntity.Remove(text);
			}
			m_Map_AccountIdentifierToUniqueId.Remove(lookupString);
		}
		m_Map_AccountIdentifierToUniqueId.Add(lookupString, accountGuid);
	}

	internal MicroBlogEntity Resolve(UserProfile userProfile)
	{
		MicroBlogEntity microBlogEntity = GetFromMapByAccountName(userProfile.AccountName);
		if (microBlogEntity != null)
		{
			if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
			{
				microBlogEntity.SetPropertiesFromUserProfile(userProfile);
			}
		}
		else
		{
			microBlogEntity = new MicroBlogEntity(userProfile, CurrentUser);
		}
		Resolve(microBlogEntity);
		return microBlogEntity;
	}

	private MicroBlogEntity Resolve(string mySiteHost, Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		MicroBlogEntity microBlogEntity = GetFromMapByAccountName(userData.NTName);
		if (microBlogEntity != null)
		{
			if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
			{
				microBlogEntity.SetPropertiesFromUserData(mySiteHost, userData);
			}
		}
		else
		{
			microBlogEntity = new MicroBlogEntity(mySiteHost, userData, CurrentUser);
		}
		Resolve(microBlogEntity);
		return microBlogEntity;
	}

	internal MicroBlogEntity Resolve(MicroBlogEntity lookupEntity)
	{
		if (lookupEntity == null)
		{
			return null;
		}
		if (UpdateMapNeeded(lookupEntity))
		{
			ULS.SendTraceTag(1577173u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicrofeedEntityDictionary.Resolve: Adding resolved entity {0}", lookupEntity.AccountName);
			AddToMap(lookupEntity);
			m_UnresolvedAccounts.Remove(lookupEntity.AccountName);
			m_UnresolvedEmails.Remove(lookupEntity.Email);
			m_UnresolvedGuids.Remove(lookupEntity.UniqueID);
			m_UnresolvedSids.Remove(lookupEntity.SID);
			if (CurrentUser.IsSelf)
			{
				if (lookupEntity.EntityType == MicroBlogEntityType.User)
				{
					CurrentUser.EnsureProfileIsFullIfCurrentUser();
					if (CurrentUser.m_IsFullProfile)
					{
						List<Microsoft.Office.Server.UserProfiles.ColleagueData> colleagueData = CurrentUser.Profile.ColleagueData;
						if (colleagueData != null && colleagueData.Count > 0)
						{
							lookupEntity.IsFollowedByMe = null != colleagueData.Find((Microsoft.Office.Server.UserProfiles.ColleagueData item) => item.RecordID == lookupEntity.RecordID);
						}
					}
				}
				else if (lookupEntity.EntityType == MicroBlogEntityType.Site)
				{
					lookupEntity.IsFollowedByMe = true;
				}
			}
			lookupEntity.IsLookedUp = true;
		}
		else
		{
			ULS.SendTraceTag(1577174u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicrofeedEntityDictionary.Resolve: Map is up to date for Entity {0}", lookupEntity.AccountName);
		}
		return lookupEntity;
	}

	internal MicroBlogEntity MBEntityFromEntityIdentifier(string mbeIdentifier, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred, SPServiceContext callerContext = null)
	{
		try
		{
			MicroBlogEntityType EntityType = MicroBlogEntityType.None;
			Guid SiteID = Guid.Empty;
			Guid WebID = Guid.Empty;
			Guid PartitionID = Guid.Empty;
			Guid UniqueID = Guid.Empty;
			switch (MBUtilities.EntityFormatFromIdentifier(mbeIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
			{
			case Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.DottedGuid:
				return EntityType switch
				{
					MicroBlogEntityType.User => MBEntityFromUserGuid(UniqueID, callerContext, lookupNow), 
					MicroBlogEntityType.Document => MBEntityFromDocGuids(SiteID, WebID, UniqueID, PartitionID), 
					MicroBlogEntityType.Site => MBEntityFromSiteGuids(SiteID, WebID, PartitionID, lookupNow), 
					MicroBlogEntityType.Tag => MBEntityFromTagGuid(UniqueID), 
					_ => throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, "MicrofeedEntityDictionary.MBEntity"), 
				};
			case Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.CacheSocialGraph:
				return EntityType switch
				{
					MicroBlogEntityType.User => MBEntityFromUserGuid(UniqueID, callerContext, lookupNow), 
					MicroBlogEntityType.Tag => MBEntityFromTagGuid(UniqueID), 
					_ => throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, "MicrofeedEntityDictionary.MBEntity"), 
				};
			case Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.SiteUrl:
			{
				MicroBlogEntityType microBlogEntityType = EntityType;
				if (microBlogEntityType == MicroBlogEntityType.Site)
				{
					return MBEntityFromSiteGuids(Guid.Empty, Guid.Empty, CurrentUser.PartitionID, lookupNow, mbeIdentifier);
				}
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, "MicrofeedEntityDictionary.MBEntity");
			}
			case Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.AccountName:
				if (string.Compare(mbeIdentifier, "CompanyFeed", StringComparison.OrdinalIgnoreCase) == 0)
				{
					return new MicroBlogEntity(Microsoft.Office.Server.Microfeed.MicrofeedConstants.CompanyFeedTagGuid, "CompanyFeed", CurrentUser);
				}
				return MBEntityFromUserName(mbeIdentifier, callerContext, lookupNow);
			default:
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, "MicrofeedEntityDictionary.MBEntity");
			}
		}
		catch (MicrofeedException ex)
		{
			if (ex.Status == SPMicrofeedStatusCode.InvalidEntityIdentifier)
			{
				ULS.SendTraceTag(1680288u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromEntityIdentifier Error: InvalidEntityIdentifier [{0}] [{1}]", (mbeIdentifier == null) ? string.Empty : mbeIdentifier, ex.ToString());
			}
			else
			{
				ULS.SendTraceTag(1122525u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromEntityIdentifier: Exception: [{0}]", ex.ToString());
			}
			throw;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(635234u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier: Exception [{0}]", ex2.ToString());
			ULS.SendTraceTag(1680289u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier Error: InvalidEntityIdentifier [{0}]", (mbeIdentifier == null) ? string.Empty : mbeIdentifier);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, ex2);
		}
	}

	internal MicroBlogEntity MBEntityFromPostIdentifier(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Deferred, SPServiceContext callerContext = null)
	{
		try
		{
			if (identifier.EntityType == MicroBlogEntityType.User)
			{
				if (identifier.ThreadOwnerSid != "1")
				{
					return MBEntityFromUserSid(identifier.ThreadOwnerSid, callerContext, lookupNow);
				}
				return MBEntityFromUserGuid(identifier.EntityUniqueId, callerContext, lookupNow);
			}
			if (identifier.EntityType == MicroBlogEntityType.Document)
			{
				return MBEntityFromDocGuids(identifier.SiteId, identifier.WebId, identifier.EntityUniqueId, identifier.PartitionId);
			}
			if (identifier.EntityType == MicroBlogEntityType.Site)
			{
				return MBEntityFromSiteGuids(identifier.SiteId, identifier.WebId, identifier.PartitionId, lookupNow, null, null, identifier.Identifier);
			}
			if (identifier.EntityType == MicroBlogEntityType.Tag)
			{
				return MBEntityFromTagGuid(identifier.EntityUniqueId);
			}
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, "MicrofeedEntityDictionary.MBEntity");
		}
		catch (MicrofeedException ex)
		{
			if (ex.Status == SPMicrofeedStatusCode.InvalidEntityIdentifier)
			{
				ULS.SendTraceTag(1680290u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier InvalidEntityIdentifier Exception: EntityIdentifier [{0}], [{1}]", (identifier == null) ? string.Empty : identifier.Identifier, ex.ToString());
			}
			else
			{
				ULS.SendTraceTag(1091656u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier: MicrofeedException: [{0}]", ex.ToString());
			}
			throw;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1091657u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier: Exception {0}", ex2.ToString());
			ULS.SendTraceTag(1680291u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Microfeed - MBUtilities.MBEntityFromPostIdentifier Error: EntityIdentifier [{0}]", (identifier == null) ? string.Empty : identifier.Identifier);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier, ex2);
		}
	}

	internal MicroBlogEntity LookUpEntity(Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData entityData)
	{
		MicroBlogEntity microBlogEntity = MBEntityFromEntityIdentifier(entityData.Identifier);
		if (microBlogEntity == null)
		{
			microBlogEntity = new MicroBlogEntity(entityData, CurrentUser);
		}
		else
		{
			microBlogEntity.SetPropertiesFromEntityData(entityData);
		}
		Resolve(microBlogEntity);
		return microBlogEntity;
	}

	internal MicroBlogEntity LookUpEntity(Guid termId, string displayText)
	{
		MicroBlogEntity microBlogEntity = MBEntityFromTagGuid(termId);
		if (microBlogEntity.Status == SPMicrofeedStatusCode.InterimPlaceholderEntity)
		{
			microBlogEntity.UpdateTagPlaceholder(displayText, termId, CurrentUser);
			Resolve(microBlogEntity);
		}
		return microBlogEntity;
	}

	internal void BulkAddSocialGraphCacheIdentifiers(List<string> followedEntities, Microsoft.Office.Server.Microfeed.Lookup lookupNow = Microsoft.Office.Server.Microfeed.Lookup.Never)
	{
		if (followedEntities == null)
		{
			return;
		}
		foreach (string followedEntity in followedEntities)
		{
			MicroBlogEntity microBlogEntity = MBEntityFromEntityIdentifier(followedEntity, lookupNow);
			if (microBlogEntity != null && !object.ReferenceEquals(microBlogEntity, CurrentUser))
			{
				microBlogEntity.IsFollowedByMe = true;
			}
		}
	}

	internal MicroBlogEntity AddFollowedColleague(UserProfile profile)
	{
		MicroBlogEntity microBlogEntity = new MicroBlogEntity(profile, CurrentUser);
		microBlogEntity.IsFollowedByMe = true;
		Resolve(microBlogEntity);
		return microBlogEntity;
	}

	internal MicroBlogEntity AddFollowedColleague(Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		if (CurrentUser.IsSelf)
		{
			SPServiceContext serviceContext = Microsoft.Office.Server.Microfeed.SPMicrofeedContext.Current.ServiceContext;
			if (serviceContext == null)
			{
				return null;
			}
			GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.Get(serviceContext);
			bool userIsSelf = CurrentUser.DecodedClaimsNameIs(DecodeClaimsAccountName(userData.NTName));
			string text = globalPersonalSitesListSyncedListLoader.GetGlobalPersonalSiteUrlForUser(userIsSelf, userData.NTName);
			if (string.IsNullOrWhiteSpace(text))
			{
				text = CurrentUser.MySiteHostUrl;
			}
			MicroBlogEntity microBlogEntity = new MicroBlogEntity(text, userData, CurrentUser);
			microBlogEntity.IsFollowedByMe = true;
			Resolve(microBlogEntity);
			return microBlogEntity;
		}
		return null;
	}

	internal MicroBlogEntity AddFollowedTag(Guid termID, string displayText)
	{
		MicroBlogEntity microBlogEntity = new MicroBlogEntity(termID, displayText, CurrentUser);
		microBlogEntity.IsFollowedByMe = true;
		Resolve(microBlogEntity);
		return microBlogEntity;
	}

	internal MicroBlogEntity AddFollowedContent(FollowedItem item)
	{
		MicroBlogEntity microBlogEntity = new MicroBlogEntity(item, CurrentUser.PartitionID, CurrentUser);
		microBlogEntity.IsFollowedByMe = true;
		Resolve(microBlogEntity);
		return microBlogEntity;
	}
}
