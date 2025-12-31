using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Directory.SharePointInterface;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "D4B5E80E-3C1B-4153-A37F-BEF19B3BA1BB")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class FollowedContent
{
	private enum FollowedViewType
	{
		Default,
		Documents,
		Sites
	}

	private const string GlobalMySiteRedirectUrl = "/MySite.aspx?MySiteRedirect={0}&Source=SP";

	private SPServiceContext m_serviceContext;

	private SPUserToken m_userToken;

	private UserProfile m_userProfile;

	private Uri m_sitesViewUri;

	private Uri m_docsViewUri;

	private bool m_hasAttemptedToFindList;

	private UserProfile Profile
	{
		get
		{
			if (m_userProfile == null)
			{
				m_userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
			}
			return m_userProfile;
		}
	}

	[ClientCallableProperty]
	public Uri FollowedDocumentsUrl => GetFollowedDocumentsUrl(null);

	[ClientCallableProperty]
	public Uri FollowedSitesUrl
	{
		get
		{
			if (IsHybridFollowFlightOn())
			{
				string hybridRemoteMySiteUrl = GetHybridRemoteMySiteUrl();
				if (!string.IsNullOrEmpty(hybridRemoteMySiteUrl))
				{
					return new Uri(hybridRemoteMySiteUrl);
				}
			}
			return GetFollowedSitesUrl(null);
		}
	}

	internal FollowedContent(UserProfile profile)
		: this(profile, SPServiceContext.Current, null)
	{
	}

	internal FollowedContent(UserProfile profile, SPServiceContext serviceContext, SPUserToken userToken)
		: this()
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		m_userProfile = profile;
		m_userToken = userToken;
		m_serviceContext = serviceContext;
	}

	[ClientCallable]
	public FollowedContent()
	{
		m_sitesViewUri = null;
		m_docsViewUri = null;
		m_userProfile = null;
	}

	internal static ULSTraceLevel GetTraceSeverityForException(Exception e)
	{
		if (e is FollowedContentException ex)
		{
			switch ((FollowedContentExceptionCode)ex.ErrorCode)
			{
			case FollowedContentExceptionCode.ItemDoesNotExist:
			case FollowedContentExceptionCode.InvalidQueryString:
			case FollowedContentExceptionCode.InvalidSubtypeValue:
			case FollowedContentExceptionCode.UntrustedSource:
			case FollowedContentExceptionCode.InternalError:
				return ULSTraceLevel.Unexpected;
			default:
				return ULSTraceLevel.High;
			}
		}
		if (e is Microsoft.Office.Server.UserProfiles.SocialDataStoreException ex2)
		{
			return (SocialDataStoreExceptionCode)ex2.ErrorCode switch
			{
				SocialDataStoreExceptionCode.SocialListNotFound => ULSTraceLevel.Unexpected, 
				SocialDataStoreExceptionCode.PersonalSiteNotFound => ULSTraceLevel.Verbose, 
				_ => ULSTraceLevel.High, 
			};
		}
		return ULSTraceLevel.Unexpected;
	}

	internal static bool IsHybridFollowFlightOn()
	{
		if (SPContext.Current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.HybridFollow);
		}
		return false;
	}

	private static Microsoft.Office.Server.UserProfiles.SPSocialDataStore GetDataStore(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext context)
	{
		return GetDataStore(context.Web);
	}

	private static Microsoft.Office.Server.UserProfiles.SPSocialDataStore GetDataStore(SPWeb web)
	{
		return new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(web);
	}

	private Uri TryRebaseUri(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		try
		{
			url = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(url, SPUrlZone.Default);
		}
		catch
		{
			if (!Microsoft.Office.Server.UserProfiles.SPS2SAppContext.IsOAuthRequest)
			{
				FollowedItem item = new FollowedItem(url);
				using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.AllowRecursionScope())
				{
					item = RefreshFollowedItem(item, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Allow);
					url = item.Url;
				}
			}
		}
		return url;
	}

	private Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext GetAppExecutionContext(string scopeName, Uri url)
	{
		return new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext(scopeName, url, m_serviceContext, m_userToken);
	}

	private Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext GetAppExecutionContext(string scopeName, UserProfile profile, SPWeb web = null)
	{
		return new Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext(scopeName, profile, web, m_serviceContext, m_userToken);
	}

	[ClientCallable]
	public bool HasGroupMembershipChangedAndSyncChanges()
	{
		SPReliabilityMonitorBase.WriteStartTag(5009886u, "HasGroupMembershipChangedAndSyncChanges: start");
		if (SPContext.Current == null || SPContext.Current.Web == null || SPContext.Current.Web.CurrentUser == null)
		{
			SPReliabilityMonitorBase.WriteFailureTag(5009887u, "HasGroupMembershipChangedAndSyncChanges: failure: could not get current user");
			ULS.SendTraceTag(5009888u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.HasGroupMembershipChangedAndSyncChanges:Exception:Could not retrieve user");
			throw new SPException("FollowedContent.HasGroupMembershipChangedAndSyncChanges:Exception:Could not retrieve user");
		}
		try
		{
			string scopeName = "FollowedContent.HasGroupMembershipChangedAndSyncChanges()";
			using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				bool result = false;
				IEnumerable<Microsoft.Office.Server.Directory.Group> groupsByMember = SPHelper.GetGroupsByMember(SPContext.Current.Web.CurrentUser.LoginName);
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(sPS2SMonitoredAppExecutionContext.Web))
				{
					result = sPSocialDataStore.HasGroupMembershipChangedAndSyncChanges(groupsByMember);
				}
				SPReliabilityMonitorBase.WriteSuccessTag(5009889u, "HasGroupMembershipChangedAndSyncChanges: success");
				return result;
			}
			throw new NotImplementedException("Remote syncing is not implemented");
		}
		catch (Exception ex)
		{
			SPReliabilityMonitorBase.WriteFailureTag(5009890u, "HasGroupMembershipChangedAndSyncChanges: failure");
			ULS.SendTraceTag(5009891u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "FollowedContent.HasGroupMembershipChangedAndSyncChanges:Exception:{0}", ex.ToString());
			throw;
		}
	}

	private static UserProfile GetUserProfile(SPServiceContext serviceContext, string loginName)
	{
		UserProfile userProfile = null;
		if (null != serviceContext && !string.IsNullOrEmpty(loginName))
		{
			try
			{
				if (UserProfileManager.IsAvailable(serviceContext))
				{
					UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(serviceContext).GetUserProfileManager();
					if (userProfileManager != null)
					{
						userProfile = userProfileManager.GetUserProfile(loginName);
						if (userProfile == null)
						{
							ULS.SendTraceTag(5009920u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "FollowedContent.GetUserProfile(): Cannot create UserProfile object for user ({0})", loginName);
						}
					}
				}
				else
				{
					ULS.SendTraceTag(5009921u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "FollowedContent.GetUserProfile(): User Profile Manager is not available");
				}
			}
			catch (UserProfileException ex)
			{
				ULS.SendExceptionTag(5009922u, ULSCat.msoulscat_SPS_ContentFollowing, ex, "FollowedContent.GetUserProfile(): exception while getting user profile: {0}");
				throw;
			}
			catch (SPException ex2)
			{
				ULS.SendExceptionTag(5009923u, ULSCat.msoulscat_SPS_ContentFollowing, ex2, "FollowedContent.GetUserProfile(): exception while getting user profile: {0}");
				throw;
			}
		}
		return userProfile;
	}

	[ClientCallable]
	public void UpdateFollowedGroupForUser(Uri contextUri, Guid groupId, string loginName)
	{
		if (null == contextUri)
		{
			throw new ArgumentNullException("contextUri");
		}
		if (Guid.Empty == groupId)
		{
			throw new ArgumentException("groupId is the empty guid");
		}
		if (loginName == null)
		{
			throw new ArgumentNullException("loginName");
		}
		SPReliabilityMonitorBase.WriteStartTag(5009924u, "UpdateFollowedGroupForUser: start");
		try
		{
			using SPSite site = new SPSite(contextUri.ToString());
			SPServiceContext context = SPServiceContext.GetContext(site);
			UserProfile userProfile = GetUserProfile(context, loginName);
			FollowedContent followedContent = new FollowedContent(userProfile);
			string scopeName = "FollowedContent.UpdateFollowedGroupForUser(" + loginName + ")";
			using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = followedContent.GetAppExecutionContext(scopeName, followedContent.Profile);
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (new SPServiceContextScope(context))
				{
					Microsoft.Office.Server.Directory.DirectorySession directorySession = new Microsoft.Office.Server.Directory.DirectorySession();
					Guid userId = directorySession.GetUserId("PrincipalName", followedContent.Profile.AccountName);
					Microsoft.Office.Server.Directory.Group obj = RetrieveUpdatedGroup(groupId, directorySession);
					if (obj != null && obj.Members != null && obj.Owners != null)
					{
						FollowedItem item = FollowedItem.CreateFollowedGroup(obj.Id, obj.DisplayName, string.IsNullOrEmpty(obj.SiteUrl) ? null : new Uri(obj.SiteUrl));
						using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds = new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(sPS2SMonitoredAppExecutionContext.Web);
						if (obj.Owners.Contains(userId) || obj.Members.Contains(userId))
						{
							followedContent.FollowGroup(obj.Id, item, sds);
						}
						else
						{
							UnfollowGroup(obj.Id, item, sds);
						}
						SPReliabilityMonitorBase.WriteSuccessTag(5009925u, "UpdateFollowedGroupForUser: success.");
						return;
					}
					ULS.SendTraceTag(5009926u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.UpdateFollowedGroupForUser: unable to retrieve group with id: ({0})", groupId.ToString());
					return;
				}
			}
			sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).UpdateFollowedGroupForUser(contextUri, groupId, loginName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5009927u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "FollowedContent.UpdateFollowedGroupForUser:Exception:{0}", ex.ToString());
			SPReliabilityMonitorBase.WriteFailureTag(5009928u, "UpdateFollowedGroupForUser: failure");
			throw;
		}
	}

	private static Microsoft.Office.Server.Directory.Group RetrieveUpdatedGroup(Guid groupId, Microsoft.Office.Server.Directory.DirectorySession session)
	{
		GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
		groupRequestSchema.Resources.Add("Id");
		groupRequestSchema.Resources.Add("SiteUrl");
		groupRequestSchema.Resources.Add("DisplayName");
		groupRequestSchema.Links.Add(new Microsoft.Office.Server.Directory.LinkRequestSchema
		{
			Name = "Members"
		});
		groupRequestSchema.Links.Add(new Microsoft.Office.Server.Directory.LinkRequestSchema
		{
			Name = "Owners"
		});
		return session.GetGroup(groupId, groupRequestSchema);
	}

	private void FollowGroup(Guid groupId, FollowedItem item, Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds)
	{
		FollowResultType followResultType = FollowResultType.Unknown;
		SPBasePermissions permsAdded = SPBasePermissions.FullMask;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(permsAdded))
		{
			followResultType = sds.Follow(item, null);
		}
		switch (followResultType)
		{
		case FollowResultType.Followed:
			NotifyMicrofeedManagerAndPopulateSecTrimCache(item);
			return;
		case FollowResultType.Refollowed:
			return;
		}
		ULS.SendTraceTag(5009929u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.UpdateFollowedGroupForUser: Could not follow group with id: ({0})", groupId);
		throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "FollowedContent.UpdateFollowedGroupForUser: Could not follow group with id: ({0})", new object[1] { groupId }));
	}

	private static void UnfollowGroup(Guid groupId, FollowedItem item, Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds)
	{
		SPBasePermissions permsAdded = SPBasePermissions.FullMask;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(permsAdded))
		{
			try
			{
				sds.Unfollow(item);
			}
			catch (FollowedContentException ex)
			{
				if (4 != ex.ErrorCode)
				{
					ULS.SendTraceTag(5009930u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.UpdateFollowedGroupForUser: Could not unfollow group with id: ({0})", groupId);
				}
				throw;
			}
		}
	}

	[ClientCallable]
	public FollowResult Follow(Uri url, FollowedItemData data)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("FollowedContent.Follow", TaggingUtilities.ReserveTag(6423130u), TaggingUtilities.ReserveTag(6423131u), TaggingUtilities.ReserveTag(6423132u));
		if (null == url)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423133u), "FollowedContent.Follow() failed: url was null");
			throw new ArgumentNullException("url");
		}
		try
		{
			if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.WebApplication != null && !SPContext.Current.Site.WebApplication.IsUserLicensedForEntity("MySites"))
			{
				SPUserEngagement.WriteLog("S0UserFollowsDocuments");
				if (Profile.DisableSocialPreferences())
				{
					ULS.SendTraceTag(6423134u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "Updating user profile after DisableSocialPreferences for user not licensed for MySites");
					Profile.Commit();
					SPUserEngagement.WriteLog("S0UserSocialPreferencesDisableSuccess");
				}
			}
			string name = "FollowedContent.Follow(" + url.ToString() + ")";
			using (new SPMonitoredScope(name))
			{
				FollowedItem followedItem = RefreshFollowedItem(new FollowedItem(url), Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Allow);
				if (data != null)
				{
					followedItem.Data = data.Properties;
				}
				if ((!ServerApplication.IsSPO || VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexUserProfileO15PortBugFix)) && followedItem.ItemType == FollowedItemType.Site)
				{
					using SPSite sPSite = new SPSite(url.ToString());
					using SPWeb sPWeb = sPSite.OpenWeb(url.LocalPath);
					if (!sPWeb.DoesUserHavePermissions(SPBasePermissions.ViewPages))
					{
						throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not follow site {0} because user has no read permissions.", new object[1] { url }));
					}
				}
				FollowResult followResult = FollowItem(followedItem, isInternal: true);
				switch (followResult.ResultType)
				{
				case FollowResultType.Unknown:
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423135u), "Action FollowedContent.Follow() finished, result unknown");
					break;
				case FollowResultType.Followed:
					sPReliabilityMonitor.Success();
					break;
				case FollowResultType.Refollowed:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423136u), "Action FollowedContent.Follow() completed, but item was already followed");
					break;
				case FollowResultType.HitFollowLimit:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423137u), "Action FollowedContent.Follow() could not follow item: item hit follow limit");
					break;
				case FollowResultType.Failed:
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423138u), "Action FollowedContent.Follow() failed");
					break;
				}
				if (followedItem.ItemType == FollowedItemType.Site)
				{
					SPUserEngagement.WriteLog("AddSiteToFollowedList", new Dictionary<string, object>
					{
						{ "siteId", followedItem.SiteId },
						{ "webId", followedItem.WebId },
						{
							"result",
							followResult.ToString()
						}
					});
				}
				PeopleManager.LogFollowingEngagementData("Follow", followedItem.ItemType.ToString(), ((followedItem.ItemType == FollowedItemType.Document) ? followedItem.UniqueId : followedItem.WebId).ToString(), followResult.ResultType.ToString());
				return followResult;
			}
		}
		catch (Exception ex)
		{
			if (ex is FollowedContentException)
			{
				switch ((FollowedContentExceptionCode)((FollowedContentException)ex).ErrorCode)
				{
				case FollowedContentExceptionCode.ItemDoesNotExist:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423139u), ex);
					break;
				case FollowedContentExceptionCode.ItemNotFound:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423168u), ex);
					break;
				case FollowedContentExceptionCode.UnsupportedItemType:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423169u), ex);
					break;
				case FollowedContentExceptionCode.UnsupportedSite:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423170u), ex);
					break;
				case FollowedContentExceptionCode.InvalidQueryString:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423171u), ex);
					break;
				default:
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423172u), "Follow: Unexpected FollowedContentExceptionCode.", new Dictionary<string, object> { 
					{
						"FollowedContentExceptionCode",
						((FollowedContentException)ex).ErrorCode
					} });
					break;
				}
			}
			else if (ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				switch ((SocialDataStoreExceptionCode)((Microsoft.Office.Server.UserProfiles.SocialDataStoreException)ex).ErrorCode)
				{
				case SocialDataStoreExceptionCode.PersonalSiteNotFound:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423173u), ex);
					break;
				case SocialDataStoreExceptionCode.CannotCreatePersonalSite:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423174u), ex);
					break;
				case SocialDataStoreExceptionCode.SocialListNotFound:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423175u), ex);
					break;
				}
			}
			else if (ex is SPException)
			{
				if (((SPException)ex).ErrorCode == -2130575339 || ((SPException)ex).ErrorCode == -2130575305 || ((SPException)ex).ErrorCode == -2130246326)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423176u), ex);
				}
				else if (((SPException)ex).ErrorCode == -2130575338)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423177u), ex);
				}
				else if (((SPException)ex).ErrorCode == -2130575257)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423178u), ex);
				}
			}
			else if (ex is UnauthorizedAccessException)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423179u), ex);
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
			}
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not follow the url {0}", new object[1] { url }));
		}
	}

	[ClientCallable]
	public FollowResult SetItemPinState(Uri uri, Guid groupId, int pinState)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SetItemPinState", TaggingUtilities.ReserveTag(6423180u), TaggingUtilities.ReserveTag(6423181u), TaggingUtilities.ReserveTag(6423182u));
		FollowedItem followedItem = null;
		if (null == uri)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423183u), "FollowedContent.SetItemPinState: uri is null");
			throw new ArgumentNullException("uri");
		}
		try
		{
			followedItem = FindAndUpdateFollowedItem(uri);
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423184u), ex, new Dictionary<string, object> { { "FindAndUpdateFollowedItemException", "SetItemPinState: Expected or Unexpected failure occurred in FindAndUpdateFollowedItem(uri)" } });
			throw;
		}
		if (followedItem == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423185u), "FollowedContent.SetItemPinState: Item could not be found");
			throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		try
		{
			followedItem.Pinned = pinState;
			FollowResult followResult = FollowItem(followedItem);
			switch (followResult.ResultType)
			{
			case FollowResultType.Followed:
			case FollowResultType.Refollowed:
				sPReliabilityMonitor.Success();
				break;
			case FollowResultType.Unknown:
			case FollowResultType.Failed:
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423186u), "FollowedContent.SetItemPinState: Result type is unknown or failed.");
				break;
			case FollowResultType.HitFollowLimit:
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423187u), "FollowedContent.SetItemPinState: Hit follow limit while updating item pinned state");
				break;
			}
			return followResult;
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423188u), ex2, new Dictionary<string, object>
			{
				{ "FollowItemException", "SetItemPinState: Expected or Unexpected failure occurred in FollowItem(item)" },
				{ "Url", uri }
			});
			if (ex2 is FollowedContentException || ex2 is SPS2SAppResourcePolicyException || ex2 is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "SetItemPinState {0}", new object[1] { uri }));
		}
	}

	[ClientCallable]
	public FollowResult FollowItem(FollowedItem item)
	{
		return FollowItem(item, isInternal: false);
	}

	private FollowResult DoLocalFollowItem(SPWeb web, FollowedItem item)
	{
		FollowedItemData data = null;
		if (item.Data != null)
		{
			data = new FollowedItemData(item.Data);
		}
		FollowResultType followResultType = FollowResultType.Unknown;
		using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(web))
		{
			followResultType = sPSocialDataStore.Follow(item, data);
		}
		if (followResultType == FollowResultType.Followed && (item.ItemType == FollowedItemType.Document || item.ItemType == FollowedItemType.Site))
		{
			NotifyMicrofeedManagerAndPopulateSecTrimCache(item);
		}
		return new FollowResult(followResultType, item);
	}

	private FollowResult DoHybridFollow(string scopeName, FollowedItem item)
	{
		Uri hybridSpoUrl = GetHybridSpoUrl();
		if (hybridSpoUrl != null && item.IsHybrid)
		{
			using (Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, hybridSpoUrl))
			{
				FollowResult followResult = sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).FollowItem(item);
				if (followResult.ResultType == FollowResultType.Followed || followResult.ResultType == FollowResultType.Refollowed)
				{
					try
					{
						using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext2 = GetAppExecutionContext(scopeName, Profile);
						sPS2SMonitoredAppExecutionContext2.EnsureInitialized();
						DoLocalFollowItem(sPS2SMonitoredAppExecutionContext2.Web, item);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(7661072u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "FollowedContent.FollowItem:Exception:{0}", ex.ToString());
					}
				}
				return followResult;
			}
		}
		throw new FollowedContentException(FollowedContentExceptionCode.InternalError, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_InternalError", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
	}

	private FollowResult FollowItem(FollowedItem item, bool isInternal)
	{
		try
		{
			bool isSPO = ServerApplication.IsSPO;
			if (item == null)
			{
				throw new ArgumentNullException("item");
			}
			if (!isInternal && Microsoft.Office.Server.UserProfiles.SPS2SAppContext.IsOAuthRequest && !Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyPrivateAPIAccess())
			{
				throw new FollowedContentException(FollowedContentExceptionCode.UntrustedSource, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_InternalError", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
			}
			string scopeName = "FollowedContent.FollowItem(" + item.Url.ToString() + ")";
			using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
			if (IsHybridFollowFlightOn() && item.IsHybrid)
			{
				ULS.SendTraceTag(7661073u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "FollowedContent hybrid following");
				return DoHybridFollow(scopeName, item);
			}
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				if (IsHybridFollowFlightOn() && isSPO)
				{
					using (Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext2 = GetAppExecutionContext(scopeName, item.Url))
					{
						UserProfile profile = (sPS2SMonitoredAppExecutionContext2.IsLocal ? Profile : ProfileLoader.GetProfileLoader().GetUserProfile());
						using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext3 = GetAppExecutionContext(scopeName, profile);
						PeopleManager.LogFollowingEngagementData(sPS2SMonitoredAppExecutionContext2.IsLocal ? " localfollow" : "Hybridfollow", item.ItemType.ToString(), ((item.ItemType == FollowedItemType.Document) ? item.UniqueId : item.SiteId).ToString(), "null");
						sPS2SMonitoredAppExecutionContext3.EnsureInitialized();
						return DoLocalFollowItem(sPS2SMonitoredAppExecutionContext3.Web, item);
					}
				}
				return DoLocalFollowItem(sPS2SMonitoredAppExecutionContext.Web, item);
			}
			ULS.SendTraceTag(7661074u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "FollowedContent cross site following");
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).FollowItem(item);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1344208u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "FollowedContent.FollowItem:Exception:{0}", ex.ToString());
			if (isInternal && (ex is SPException || ex is UnauthorizedAccessException))
			{
				throw;
			}
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not follow the item {0}", new object[1] { item.Url }));
		}
	}

	[ClientCallable]
	public void StopFollowing(Uri url)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("StopFollowing", TaggingUtilities.ReserveTag(6423189u), TaggingUtilities.ReserveTag(6423190u), TaggingUtilities.ReserveTag(6423191u));
		if (null == url)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423192u), "FollowedContent.StopFollowing() failed: url was null");
			throw new ArgumentNullException("url");
		}
		string scopeName = "FollowedContent.StopFollowing(" + url.ToString() + ")";
		FollowedItem followedItem = null;
		using (Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile))
		{
			try
			{
				if (sPS2SMonitoredAppExecutionContext.IsLocal)
				{
					using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
					{
						followedItem = new FollowedItem(url);
						sPSocialDataStore.Unfollow(followedItem);
					}
					if (!ServerApplication.IsSPO && followedItem != null && IsHybridFollowFlightOn() && followedItem.ItemType == FollowedItemType.Site)
					{
						Uri hybridSpoUrl = GetHybridSpoUrl();
						if (hybridSpoUrl != null)
						{
							ULS.SendTraceTag(7661075u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "stop following");
							try
							{
								using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext2 = GetAppExecutionContext(scopeName, hybridSpoUrl);
								sPS2SMonitoredAppExecutionContext2.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).StopFollowing(followedItem.Url);
							}
							catch (Exception e)
							{
								ULS.SendTraceTag(8943429u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, sPS2SMonitoredAppExecutionContext.GetExceptionLogText(e, "Could not stop following the item {0}", followedItem.Url));
							}
						}
					}
				}
				else
				{
					ULS.SendTraceTag(7661076u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "FollowedContent remote StopFollowing");
					sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).StopFollowing(url);
				}
				sPReliabilityMonitor.Success();
			}
			catch (Exception ex)
			{
				if (ex is FollowedContentException && ((FollowedContentException)ex).ErrorCode == 4)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423193u), ex);
				}
				if (ex is FollowedContentException && ((FollowedContentException)ex).ErrorCode == 5)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423194u), ex);
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(ex);
				}
				if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
				{
					throw;
				}
				throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not stop following the item {0}", new object[1] { url }));
			}
		}
		PeopleManager.LogFollowingEngagementData("StopFollowing", (followedItem != null) ? followedItem.ItemType.ToString() : "null", (followedItem != null) ? ((followedItem.ItemType == FollowedItemType.Document) ? followedItem.UniqueId : followedItem.SiteId).ToString() : "null", "null");
	}

	[ClientCallable]
	public bool IsFollowed(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string scopeName = "FollowedContent.IsFollowed(" + url.ToString() + ")";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					return sPSocialDataStore.IsFollowed(new FollowedItem(url));
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).IsFollowed(url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(856661u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not get followed status for the item {0}", url));
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not get followed status for the item {0}", new object[1] { url }));
		}
	}

	[ClientCallable]
	public FollowedStatus GetFollowedStatus(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string text = "FollowedContent.GetFollowedStatus(" + url.ToString() + ")";
		using (new SPMonitoredScope(text))
		{
			try
			{
				if (IsValidUrl(url, out var item))
				{
					if (IsFollowed(item.Url))
					{
						return FollowedStatus.Followed;
					}
					return FollowedStatus.NotFollowed;
				}
				return FollowedStatus.NotFollowable;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(856662u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "{0}: Unexpected exception: {1}", text, ex.ToString());
				if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
				{
					throw;
				}
				throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not get the followed status {0}", new object[1] { url }));
			}
		}
	}

	[ClientCallable]
	public FollowedItem GetItem(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string scopeName = "FollowedContent.GetItem(" + url.ToString() + ")";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			url = TryRebaseUri(url);
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					FollowedItem followedItem = new FollowedItem(url);
					if (sPSocialDataStore.Load(followedItem))
					{
						return followedItem;
					}
					return null;
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetItem(url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(856663u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not get followed item {0}", url));
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not get followed item {0}", new object[1] { url }));
		}
	}

	[ClientCallable]
	public FollowedItem[] GetItems(FollowedContentQueryOptions options, int subtype)
	{
		string scopeName = string.Concat("FollowedContent.GetItems(", subtype, ",", options, ")");
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					return sPSocialDataStore.GetFollowedItems(options, subtype);
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetItems(options, subtype);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(856664u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not get followed items"));
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, "Could not get followed items");
		}
	}

	[ClientCallable]
	public FollowedItem[] GetGroups(int rowLimit)
	{
		string scopeName = "FollowedContent.GetGroups()";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					return sPSocialDataStore.GetOrderedGroups(rowLimit);
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetGroups(rowLimit);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5871233u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not get ordered groups"));
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, "Could not get ordered groups");
		}
	}

	[ClientCallable]
	public void UpdateData(Uri url, FollowedItemData data)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string scopeName = "FollowedContent.UpdateData(" + url.ToString() + ")";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			url = TryRebaseUri(url);
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					FollowedItem item = new FollowedItem(url);
					if (sPSocialDataStore.Load(item))
					{
						FollowedItem followedItem = RefreshFollowedItem(item, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Allow);
						if (followedItem != null)
						{
							sPSocialDataStore.UpdateItemData(item, followedItem, data);
						}
					}
					return;
				}
			}
			sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).UpdateData(url, data);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(856665u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not update followed item {0}", url));
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not update followed item {0}", new object[1] { url }));
		}
	}

	[ClientCallable]
	public FollowedItem RefreshFollowedItem(FollowedItem item)
	{
		return RefreshFollowedItem(item, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block, isInternal: false);
	}

	private FollowedItem RefreshFollowedItem(FollowedItem item, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy policy, bool isInternal = true)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		string scopeName = "FollowedContent.RefreshFollowedItem(item.Url=" + item.Url.ToString() + ", policy=" + policy.ToString() + ")";
		Uri url = TryRebaseUri(item.Url);
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, url);
		sPS2SMonitoredAppExecutionContext.UseAuthorityOnlyRouting = true;
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				FollowedItem followedItem = item.RecreateByReferencedItem(sPS2SMonitoredAppExecutionContext.Site, sPS2SMonitoredAppExecutionContext.Web);
				if (!ServerApplication.IsSPO && IsHybridFollowFlightOn())
				{
					ULS.SendTraceTag(7661077u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "refollow hybrid item");
					followedItem.IsHybrid = Profile.IsFollowingHybridSetting() && FollowedItemType.Site == followedItem.ItemType;
				}
				return followedItem;
			}
			ULS.SendTraceTag(7661078u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "remote refollow item");
			if (isInternal && ServerApplication.IsSPO && IsHybridFollowFlightOn() && FollowedItemType.Site == item.ItemType)
			{
				return item;
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(policy).RefreshFollowedItem(item);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6423195u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not refresh followed item {0}", item.Url));
			if (isInternal && (ex is SPException || ex is UnauthorizedAccessException))
			{
				throw;
			}
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			if (ex is FileNotFoundException || (ex is ArgumentException && ex.Message.Contains(SPResource.GetString("ItemGone"))))
			{
				throw new FollowedContentException(FollowedContentExceptionCode.ItemNotFound, string.Format(CultureInfo.InvariantCulture, "Could not find item {0}", new object[1] { item.Url }));
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "RefreshFollowedItem: Item: {0}.  Exception: {1}", new object[2] { item.Url, ex.Message }));
		}
	}

	[ClientCallable]
	public FollowedItem FindAndUpdateFollowedGroup(Guid groupId)
	{
		FollowedItem followedItem = null;
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("FindAndUpdateFollowedGroup", TaggingUtilities.ReserveTag(5009931u), TaggingUtilities.ReserveTag(5009933u), TaggingUtilities.ReserveTag(5788317u));
		try
		{
			if (Guid.Empty == groupId)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5788318u), "FindAndUpdateFollowedGroup: groupId was the empty Guid");
				throw new ArgumentException("FindAndUpdateFollowedGroup: groupId was the empty Guid");
			}
			GroupAndUserStatus groupAndUserStatus = SPHelper.GetGroupAndUserStatus(SPContext.Current.Web.CurrentUser.LoginName, groupId);
			if (groupAndUserStatus == null || groupAndUserStatus.Group == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5788319u), "Could not retrieve group " + groupId);
				throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not retrieve group {0}", new object[1] { groupId }));
			}
			string scopeName = "FollowedContent.FindAndUpdateFollowedGroup(" + groupId.ToString() + ")";
			using (Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile))
			{
				try
				{
					if (!sPS2SMonitoredAppExecutionContext.IsLocal)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5788320u), "Remote not implemented");
						throw new NotImplementedException("Remote not implemented");
					}
					if (groupAndUserStatus.Status == GroupMembershipStatus.None)
					{
						flag = true;
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5009932u), "The item isn't followed");
						throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
					}
					string siteUrl = groupAndUserStatus.Group.SiteUrl;
					Uri uri = null;
					if (!string.IsNullOrEmpty(siteUrl))
					{
						uri = new Uri(siteUrl);
					}
					followedItem = FollowedItem.CreateFollowedGroup(groupId, groupAndUserStatus.Group.DisplayName, uri);
					using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(sPS2SMonitoredAppExecutionContext))
					{
						sPSocialDataStore.UpdateItemData(followedItem, followedItem, null);
					}
					sPReliabilityMonitor.Success();
				}
				catch (Exception ex)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5009934u), ex);
					if (!flag)
					{
						ULS.SendTraceTag(5009935u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(ex, "Could not update followed group {0}", groupId));
					}
					throw;
				}
			}
			return followedItem.ConvertToZone(ServerApplication.CurrentUrlZone);
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	private FollowedItem FindAndUpdateLocalFollowedItem(Uri url, Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext ctx, SPReliabilityMonitor monitor)
	{
		ULS.SendTraceTag(7661079u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "update local followed item");
		using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(ctx))
		{
			FollowedItem item = new FollowedItem(url);
			sPSocialDataStore.Load(item);
			using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.AllowRecursionScope())
			{
				FollowedItem followedItem = RefreshFollowedItem(item, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Allow);
				if (followedItem != null)
				{
					sPSocialDataStore.UpdateItemData(item, followedItem, null);
					FollowedItem result = followedItem.ConvertToZone(ServerApplication.CurrentUrlZone);
					monitor.Success();
					return result;
				}
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423200u), "FindAndUpdateFollowedItem: RefreshFollowedItem returned null");
			}
		}
		return null;
	}

	private static FollowedItem FindAndUpdateRemoteFollowedItem(Uri url, Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext ctx, SPReliabilityMonitor monitor)
	{
		FollowedItem followedItem = null;
		if (IsHybridFollowFlightOn() && ServerApplication.IsSPO)
		{
			ULS.SendTraceTag(7661080u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "FollowedContent hybrid FindAndUpdateRemoteFollowedItem");
			using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStore(ctx);
			followedItem = new FollowedItem(url);
			sPSocialDataStore.Load(followedItem);
		}
		else
		{
			ULS.SendTraceTag(7661081u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Monitorable, "FindAndUpdateRemoteFollowedItem");
			followedItem = ctx.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).FindAndUpdateFollowedItem(url);
		}
		if (followedItem == null)
		{
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423201u), "FindAndUpdateFollowedItem: Proxied call to FindAndUpdateFollowedItem returned null");
		}
		else
		{
			monitor.Success();
		}
		return followedItem;
	}

	[ClientCallable]
	public FollowedItem FindAndUpdateFollowedItem(Uri url)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("FindAndUpdateFollowedItem", TaggingUtilities.ReserveTag(6423196u), TaggingUtilities.ReserveTag(6423197u), TaggingUtilities.ReserveTag(6423198u));
		if (null == url)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423199u), "FindAndUpdateFollowedItem: url was null");
			throw new ArgumentNullException("url");
		}
		string scopeName = "FollowedContent.FindAndUpdateFollowedItem(" + url.ToString() + ")";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile);
		try
		{
			url = TryRebaseUri(url);
			FollowedItem followedItem = null;
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				return FindAndUpdateLocalFollowedItem(url, sPS2SMonitoredAppExecutionContext, sPReliabilityMonitor);
			}
			return FindAndUpdateRemoteFollowedItem(url, sPS2SMonitoredAppExecutionContext, sPReliabilityMonitor);
		}
		catch (Exception ex)
		{
			if (ex is FollowedContentException)
			{
				switch (((FollowedContentException)ex).ErrorCode)
				{
				case 4:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423202u), ex);
					break;
				case 12:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423203u), ex);
					break;
				case 7:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423232u), ex);
					break;
				case 10:
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423233u), ex);
					break;
				default:
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6423234u), ex, new Dictionary<string, object> { 
					{
						"FollowedContentExceptionCode",
						((FollowedContentException)ex).ErrorCode
					} });
					break;
				}
			}
			else if (ex is SPException)
			{
				if (((SPException)ex).ErrorCode == -2130575339 || ((SPException)ex).ErrorCode == -2130575305 || ((SPException)ex).ErrorCode == -2130246326)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423235u), ex);
				}
				else if (((SPException)ex).ErrorCode == -2130575338)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423236u), ex);
				}
			}
			else if (ex is UnauthorizedAccessException)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6423237u), ex);
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
			}
			if (ex is FollowedContentException || ex is SPS2SAppResourcePolicyException || ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException)
			{
				throw;
			}
			throw new FollowedContentException(FollowedContentExceptionCode.InternalError, string.Format(CultureInfo.InvariantCulture, "Could not open followed item {0}", new object[1] { url }));
		}
	}

	private Uri GetViewUrlById(Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds, FollowedViewType type)
	{
		if (sds == null)
		{
			throw new ArgumentNullException("sds");
		}
		string name = "FollowedContent.GetViewUrlById(" + type.ToString() + ")";
		using (new SPMonitoredScope(name))
		{
			if (!m_hasAttemptedToFindList)
			{
				m_hasAttemptedToFindList = true;
				if (sds.List != null)
				{
					SPList list = sds.List;
					foreach (SPView view in list.Views)
					{
						if (int.Parse(view.BaseViewID, CultureInfo.InvariantCulture) == 1)
						{
							m_docsViewUri = new Uri(list.ParentWeb.Site.MakeFullUrl(view.Url));
						}
						if (int.Parse(view.BaseViewID, CultureInfo.InvariantCulture) == 2)
						{
							m_sitesViewUri = new Uri(list.ParentWeb.Site.MakeFullUrl(view.Url));
						}
					}
				}
			}
			return type switch
			{
				FollowedViewType.Documents => m_docsViewUri, 
				FollowedViewType.Sites => m_sitesViewUri, 
				_ => m_docsViewUri, 
			};
		}
	}

	private bool IsValidUrl(Uri url, out FollowedItem item)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		string name = "FollowedContent.IsValidUrl(" + url.ToString() + ")";
		using (new SPMonitoredScope(name))
		{
			try
			{
				FollowedItem item2 = new FollowedItem(url);
				item = RefreshFollowedItem(item2, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Allow);
				return item != null;
			}
			catch
			{
				item = null;
			}
		}
		return false;
	}

	private void NotifyMicrofeedManagerAndPopulateSecTrimCache(FollowedItem item)
	{
		try
		{
			if (item == null)
			{
				throw new ArgumentNullException("item");
			}
			if (item.ItemType != FollowedItemType.Document && item.ItemType != FollowedItemType.Site)
			{
				ULS.SendTraceTag(2409813u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.NotifyMicrofeedManagerAndPopulateSecTrimCache:Unexpected Follow-able item: {0} for {1}", item.ItemType.ToString(), item.Url.ToString());
				return;
			}
			bool flag = false;
			if (HttpContext.Current != null && HttpContext.Current.User != null && HttpContext.Current.User.Identity != null && HttpContext.Current.User.Identity.Name != null)
			{
				flag = true;
			}
			else
			{
				ULS.SendTraceTag(2409814u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Verbose, "Info: NotifyMicrofeedManagerAndPopulateSecTrimCache called with ServiceContext");
			}
			string name = "FollowedContent.NotifyMicrofeedManagerAndPopulateSecTrimCache(itemUrl:" + item.Url.ToString() + ")";
			using (new SPMonitoredScope(name))
			{
				SPMicrofeedDataLink sPMicrofeedDataLink = null;
				SPServiceContext context = null;
				if (!flag)
				{
					using SPSite site = new SPSite(item.SiteId);
					context = SPServiceContext.GetContext(site);
				}
				SPMicrofeedManager sPMicrofeedManager = new SPMicrofeedManager(Profile, context);
				SPMicrofeedManager.MakePublisher(Profile.PartitionID, item);
				Uri uri = new Uri(item.Url.AbsoluteUri);
				if (Profile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowContent))
				{
					SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
					if (item.ItemType == FollowedItemType.Document)
					{
						sPMicrofeedDataLink = new SPMicrofeedDataLink("{Content}", item.UniqueId, item.Title, item.Url.AbsoluteUri, SPMicrofeedDataLinkTypes.Document);
						sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.ContentFollowingPost";
					}
					else
					{
						sPMicrofeedDataLink = new SPMicrofeedDataLink("{Site}", item.Title, item.Url.AbsoluteUri, SPMicrofeedDataLinkTypes.Uri);
						sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.SiteFollowingPost";
					}
					sPMicrofeedPostOptions.DataLinks.Add(sPMicrofeedDataLink);
					sPMicrofeedPostOptions.ContentUri = new Uri(uri.AbsoluteUri);
					sPMicrofeedManager.Post(sPMicrofeedPostOptions);
				}
				sPMicrofeedManager.CurrentUser.AddUriToSecurityTrimAccessCache(uri);
				if (item.ItemType == FollowedItemType.Site)
				{
					Uri trimmableURI = new Uri(uri.AbsoluteUri.TrimEnd('/') + "/Lists/PublishedFeed/FEB96200-6E92-41DB-856B-E8702BCDF33A");
					sPMicrofeedManager.CurrentUser.AddUriToSecurityTrimAccessCache(trimmableURI);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1344211u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(ex), "FollowedContent.NotifyMicrofeedManagerAndPopulateSecTrimCache:Exception:{0}", ex.ToString());
		}
	}

	internal Uri GetFollowedDocumentsUrl(SPWeb personalSiteWeb)
	{
		string scopeName = "FollowedContent.get_FollowedDocumentsUrl()";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile, personalSiteWeb);
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					return GetViewUrlById(sds, FollowedViewType.Documents);
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).FollowedDocumentsUrl;
		}
		catch (Exception e)
		{
			ULS.SendTraceTag(1344206u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(e), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(e, "Could not find followed documents url"));
			throw;
		}
	}

	internal Uri GetFollowedSitesUrl(SPWeb personalSiteWeb)
	{
		string scopeName = "FollowedContent.get_FollowedSitesUrl()";
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitoredAppExecutionContext sPS2SMonitoredAppExecutionContext = GetAppExecutionContext(scopeName, Profile, personalSiteWeb);
		try
		{
			if (sPS2SMonitoredAppExecutionContext.IsLocal)
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sds = GetDataStore(sPS2SMonitoredAppExecutionContext))
				{
					return GetViewUrlById(sds, FollowedViewType.Sites);
				}
			}
			return sPS2SMonitoredAppExecutionContext.GetApplication<Microsoft.Office.Server.UserProfiles.FollowedContentProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).FollowedSitesUrl;
		}
		catch (Exception e)
		{
			ULS.SendTraceTag(1344207u, ULSCat.msoulscat_SPS_ContentFollowing, GetTraceSeverityForException(e), sPS2SMonitoredAppExecutionContext.GetExceptionLogText(e, "Could not find followed sites url"));
			throw;
		}
	}

	internal string GetHybridFollowDocumentUrl()
	{
		if (Profile.IsFollowingHybridSetting())
		{
			string additionalNodes = "/" + SPUtility.ConcatUrls(SPUtility.ContextLayoutsFolder, "MySite.aspx?MySiteRedirect=FollowedDocuments");
			return SPUrlUtility.CombineUrl(UrlUtility.EnsureTrailingSlash(Profile.HybridRemotePersonalSiteHostUrl.ToString()), additionalNodes);
		}
		return string.Empty;
	}

	internal string GetHybridRemoteMySiteUrl()
	{
		if (Profile.IsFollowingHybridSetting())
		{
			string additionalNodes = string.Format(CultureInfo.InvariantCulture, "/MySite.aspx?MySiteRedirect={0}&Source=SP", new object[1] { "AllSites" });
			return SPUrlUtility.CombineUrl(Profile.HybridRemotePersonalSiteHostUrl.ToString(), SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, additionalNodes));
		}
		return string.Empty;
	}

	private Uri GetHybridSpoUrl()
	{
		if (!Profile.IsFollowingHybridSetting())
		{
			return null;
		}
		return Profile.HybridRemotePersonalSiteHostUrl;
	}
}
