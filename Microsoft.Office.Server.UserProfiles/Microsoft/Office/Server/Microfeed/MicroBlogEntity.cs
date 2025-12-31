using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(ServerTypeId = "CBA4E400-5969-4C8D-9DC8-9210A99A9003", ValueObject = true)]
[Obsolete("Please use SPSocialActor instead", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MicroBlogEntity
{
	internal enum Placeholder
	{
		UserAccount,
		UserEmail,
		UserGuid,
		UserSid,
		Document,
		Farm
	}

	internal int EmailOptIn;

	private bool SocialDataAvailable;

	internal string MySiteHostUrl;

	internal bool? m_HasPersistedPubFeed;

	internal bool m_IsFullProfile;

	private string m_tagProfileUrl;

	private Microsoft.Office.Server.Microfeed.MicrofeedProfile m_FeedProps;

	private UserProfile currentUserProfile;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer m_SecurityTrimmer;

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedStatusCode Status { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string DisplayName { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Email { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string LatestPost { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Title { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri PictureURI { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri PersonalURI { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri EntityURI { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri FollowedContentURI { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Description { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string AccountName { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public MicroBlogEntityType EntityType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Identifier { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string LibraryName { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri LibraryUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsFollowedByMe { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanFollow { get; internal set; }

	internal SPMicrofeedStatusCode PersonalSiteNotFoundCode
	{
		get
		{
			if (IsSelf)
			{
				if (currentUserProfile.CanUseMicrobloggingAndFollowing)
				{
					return GetPersonalSiteNotFoundCodeEx();
				}
				return SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCannotCreate;
			}
			return SPMicrofeedStatusCode.ErrorPersonalSiteNotFound;
		}
	}

	internal SPMicrofeedManager Manager { get; private set; }

	internal SPMFPDManager PostDefinitionManager { get; set; }

	internal SPServiceContext ServiceContext { get; set; }

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection AggregratedCacheEntries { get; private set; }

	internal Guid SiteID { get; set; }

	internal Guid WebID { get; set; }

	internal Guid PartitionID { get; private set; }

	internal Guid UniqueID { get; set; }

	internal Guid ListID { get; private set; }

	internal string SID { get; private set; }

	internal long RecordID { get; private set; }

	internal bool IsAdmin { get; set; }

	internal bool IsFeedActivityPublic { get; private set; }

	internal bool IsLookedUp { get; set; }

	internal int? WebTemplateId { get; set; }

	internal PersonalSiteCapabilities UserCapabilities { get; set; }

	internal string TagProfileUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_tagProfileUrl))
			{
				m_tagProfileUrl = MBUtilities.GetTagProfilePageUrl(MySiteHostUrl);
			}
			return m_tagProfileUrl;
		}
	}

	internal bool EmailNotificationsEnabled => Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(ServiceContext).GetMySiteMicroblogEMailsEnabled(PartitionID);

	internal UserProfile Profile => currentUserProfile;

	internal bool SetAsSelfForPrivateProfileOperation { get; set; }

	internal bool IsSelf
	{
		get
		{
			if (SetAsSelfForPrivateProfileOperation)
			{
				return true;
			}
			if (currentUserProfile != null)
			{
				return currentUserProfile.IsSelf;
			}
			return false;
		}
	}

	internal Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary UserDictionary { get; private set; }

	internal int NumCacheEntries
	{
		get
		{
			if (AggregratedCacheEntries != null)
			{
				return AggregratedCacheEntries.Count;
			}
			return 0;
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer SecurityTrimmer
	{
		get
		{
			if (m_SecurityTrimmer == null)
			{
				m_SecurityTrimmer = CreateSecurityTrimmer();
			}
			return m_SecurityTrimmer;
		}
	}

	internal int MentionsCount
	{
		get
		{
			if (m_FeedProps != null)
			{
				return m_FeedProps.GetUnreadMentionsCount();
			}
			ULS.SendTraceTag(1713487u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.MentionsCount called for non current user");
			return 0;
		}
	}

	private MicroBlogEntity(MicroBlogEntityType mbEntityType, MicroBlogEntity currentUser = null)
	{
		Status = SPMicrofeedStatusCode.Success;
		EntityType = mbEntityType;
		AccountName = string.Empty;
		Description = string.Empty;
		DisplayName = string.Empty;
		Email = string.Empty;
		EntityURI = null;
		PersonalURI = null;
		FollowedContentURI = null;
		Identifier = string.Empty;
		LatestPost = string.Empty;
		Title = string.Empty;
		SiteID = Guid.Empty;
		WebID = Guid.Empty;
		UniqueID = Guid.Empty;
		ListID = Guid.Empty;
		PartitionID = Guid.Empty;
		RecordID = -1L;
		IsFollowedByMe = false;
		SID = "1";
		IsLookedUp = false;
		UserCapabilities = PersonalSiteCapabilities.None;
		if (m_FeedProps == null)
		{
			m_FeedProps = new Microsoft.Office.Server.Microfeed.MicrofeedProfile(this);
		}
		if (currentUser != null)
		{
			SetCanFollow(currentUser);
		}
	}

	internal MicroBlogEntity(Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData entityData, MicroBlogEntity currentUser = null)
		: this((MicroBlogEntityType)entityData.EntityType, currentUser)
	{
		SetPropertiesFromEntityData(entityData);
	}

	internal MicroBlogEntity(UserProfile userProfile, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.User, currentUser)
	{
		try
		{
			MBUtilities.Validate_UserProfile(ref userProfile, "MicroBlogEntity.CTOR");
			SetPropertiesFromUserProfile(userProfile);
			if (userProfile.IsSelf)
			{
				currentUserProfile = userProfile;
				CanFollow = false;
			}
			bool flag = false;
			PersonalURI = userProfile.PersonalUrl;
			string siteUrl = null;
			string entityIdentifier = null;
			if (!string.IsNullOrWhiteSpace(userProfile.FeedIdentifier) && MBUtilities.FeedIdentifier(userProfile.FeedIdentifier, ref siteUrl, ref entityIdentifier))
			{
				flag = true;
				if (!userProfile.IsPersonalSiteRemote)
				{
					siteUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(siteUrl);
					Uri uri = new Uri(siteUrl);
					string text = MBUtilities.SerializeUrlForStorage(userProfile.PersonalUrl.GetLeftPart(UriPartial.Authority));
					string leftPart = uri.GetLeftPart(UriPartial.Authority);
					if (!string.Equals(text, leftPart, StringComparison.OrdinalIgnoreCase))
					{
						ULS.SendTraceTag(2380807u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Local FeedIdentifier zone mismatch. Identifier:'{0}'; DefaultZoneAuthority:'{1}'; PersistedZoneAuthority:'{2}'", userProfile.FeedIdentifier, text, leftPart);
						flag = false;
					}
					else if (Uri.Compare(uri, userProfile.PersonalUrl, UriComponents.Path, UriFormat.SafeUnescaped, StringComparison.OrdinalIgnoreCase) != 0)
					{
						ULS.SendTraceTag(2427009u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "FeedIdentifier path mismatch. Identifier:'{0}'; FeedUrl:'{1}'; PersonalUrl:'{2}'", userProfile.FeedIdentifier, uri, userProfile.PersonalUrl);
						flag = false;
					}
				}
				Status = SPMicrofeedStatusCode.Success;
			}
			if (!flag)
			{
				Status = PersonalSiteNotFoundCode;
				if (userProfile.IsSelf)
				{
					string[] names = Enum.GetNames(typeof(Microsoft.Office.Server.Microfeed.ProfileSource));
					foreach (string text2 in names)
					{
						if (text2 == "nonCached")
						{
							SPServiceContext context = SPServiceContext.Current;
							MBUtilities.Validate_ServiceContext(ref context, "MicroBlogEntity");
							UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
							if (userProfileManager == null)
							{
								throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
							}
							UserProfile userProfile2 = userProfileManager.GetUserProfile(AccountName, doNotResolveToMasterAccount: false, loadFullProfile: true);
							MBUtilities.Validate_UserProfile(ref userProfile2, "MicroBlogEntity.CTOR.2");
							currentUserProfile = userProfile2;
							userProfile = userProfile2;
						}
						if (FeedIdentifierHelper(userProfile, text2, ref siteUrl, ref entityIdentifier) == SPMicrofeedStatusCode.Success)
						{
							Status = SPMicrofeedStatusCode.Success;
							SetPropertiesAfterValidFeedIdentifierFound(siteUrl, userProfile, entityIdentifier);
							break;
						}
					}
				}
			}
			if (Status != SPMicrofeedStatusCode.Success)
			{
				return;
			}
			PersonalURI = MBUtilities.StringToUri(siteUrl);
			MicroBlogEntityType EntityType = MicroBlogEntityType.None;
			Guid SiteID = Guid.Empty;
			Guid WebID = Guid.Empty;
			Guid PartitionID = Guid.Empty;
			Guid UniqueID = Guid.Empty;
			if (!MBUtilities.EntityGuidsFromIdentifier(entityIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
			{
				Status = SPMicrofeedStatusCode.InvalidEntityIdentifier;
				ULS.SendTraceTag(3728205u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "User profile has InvalidEntityIdentifier. {0}. {1}", userProfile.PersonalUrl, entityIdentifier);
				return;
			}
			if (PartitionID != userProfile.PartitionID)
			{
				Status = SPMicrofeedStatusCode.IncorrectTenantPartition;
				ULS.SendTraceTag(3728206u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "User profile has IncorrectTenantPartition. {0}. {1}", userProfile.PersonalUrl, entityIdentifier);
				return;
			}
			if (EntityType != MicroBlogEntityType.User)
			{
				Status = SPMicrofeedStatusCode.UnexpectedEntityType;
				ULS.SendTraceTag(3728207u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "User profile has UnexpectedEntityType. {0}. {1}", userProfile.PersonalUrl, entityIdentifier);
				return;
			}
			this.UniqueID = userProfile.ID;
			this.SiteID = SiteID;
			this.WebID = WebID;
			ListID = UniqueID;
			Identifier = MBUtilities.EntityIdentifier(this);
			if (!string.IsNullOrWhiteSpace(MySiteHostUrl) && IsSelf && IsSameServer(userProfile.PersonalUrl, MBUtilities.StringToUri(MySiteHostUrl)))
			{
				m_FeedProps = new Microsoft.Office.Server.Microfeed.MicrofeedProfile(this);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(635230u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity CTOR: Exception:[{0}]", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerError_Initialization, "MicroBlogEntity", ex);
		}
	}

	internal MicroBlogEntity(string mySiteHost, Microsoft.Office.Server.UserProfiles.Cache.UserData userData, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.User, currentUser)
	{
		SetPropertiesFromUserData(mySiteHost, userData);
	}

	internal MicroBlogEntity(string accountName, Placeholder tempEntity, Guid partitionId, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.User, currentUser)
	{
		InitializePlaceholder(accountName, (tempEntity == Placeholder.UserEmail) ? accountName : null, Guid.NewGuid(), partitionId);
	}

	internal MicroBlogEntity(Guid userGuid, Guid partitionId, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.User, currentUser)
	{
		InitializePlaceholder(userGuid.ToString("N"), null, userGuid, partitionId);
	}

	private void InitializePlaceholder(string accountName, string eMail, Guid uniqueId, Guid partitionId)
	{
		Status = SPMicrofeedStatusCode.InterimPlaceholderEntity;
		Identifier = Status.ToString();
		AccountName = accountName;
		Email = eMail;
		UniqueID = uniqueId;
		PartitionID = partitionId;
	}

	internal MicroBlogEntity(Guid siteId, Guid webId, Guid uniqueId, Guid partitionId, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.Document, currentUser)
	{
		SiteID = siteId;
		WebID = webId;
		UniqueID = uniqueId;
		PartitionID = partitionId;
		AccountName = MBUtilities.CreateUniqueID(siteId, webId, uniqueId);
		Identifier = MBUtilities.EntityIdentifier(this);
		Status = SPMicrofeedStatusCode.InterimPlaceholderEntity;
	}

	internal MicroBlogEntity(Guid siteId, Guid webId, Guid partitionId, MicroBlogEntity currentUser = null)
		: this(MicroBlogEntityType.Site, currentUser)
	{
		SiteID = siteId;
		WebID = webId;
		UniqueID = siteId;
		PartitionID = partitionId;
		AccountName = MBUtilities.CreateUniqueID(SiteID, WebID, UniqueID);
		Identifier = MBUtilities.EntityIdentifier(this);
		Status = SPMicrofeedStatusCode.InterimPlaceholderEntity;
	}

	internal MicroBlogEntity(FollowedItem followedItem, Guid partitionId, MicroBlogEntity currentUser = null)
		: this((followedItem.ItemType == FollowedItemType.Document) ? MicroBlogEntityType.Document : MicroBlogEntityType.Site, currentUser)
	{
		SiteID = followedItem.SiteId;
		WebID = followedItem.WebId;
		_ = followedItem.UniqueId;
		if (Guid.Empty != followedItem.UniqueId)
		{
			UniqueID = followedItem.UniqueId;
			EntityType = MicroBlogEntityType.Document;
			AccountName = SiteID.ToString() + "." + UniqueID.ToString();
		}
		else
		{
			UniqueID = followedItem.SiteId;
			EntityType = MicroBlogEntityType.Site;
			AccountName = MBUtilities.CreateUniqueID(followedItem.SiteId, followedItem.WebId, followedItem.SiteId);
		}
		DisplayName = followedItem.Title;
		EntityURI = followedItem.Url;
		PersonalURI = followedItem.Url;
		PartitionID = partitionId;
		if (string.IsNullOrEmpty(DisplayName))
		{
			Status = SPMicrofeedStatusCode.InterimPlaceholderEntity;
		}
		Identifier = MBUtilities.EntityIdentifier(this);
	}

	internal MicroBlogEntity(Guid termId, string displayText, MicroBlogEntity currentUser)
		: this(MicroBlogEntityType.Tag, currentUser)
	{
		UniqueID = termId;
		PartitionID = currentUser.PartitionID;
		WebID = Guid.Empty;
		SiteID = Guid.Empty;
		DisplayName = displayText;
		AccountName = termId.ToString();
		SetTagURI(displayText, termId, currentUser);
		Identifier = MBUtilities.EntityIdentifier(this);
	}

	internal static MicroBlogEntity ToServer(Microsoft.SharePoint.Client.Microfeed.MicroBlogEntity clientObj)
	{
		MicroBlogEntity microBlogEntity = new MicroBlogEntity((MicroBlogEntityType)clientObj.EntityType);
		microBlogEntity.AccountName = clientObj.AccountName;
		microBlogEntity.Description = clientObj.Description;
		microBlogEntity.DisplayName = clientObj.DisplayName;
		microBlogEntity.Email = clientObj.Email;
		microBlogEntity.EntityURI = MBUtilities.StringToUri(clientObj.EntityURI);
		microBlogEntity.FollowedContentURI = MBUtilities.StringToUri(clientObj.FollowedContentURI);
		microBlogEntity.Identifier = clientObj.Identifier;
		microBlogEntity.IsFollowedByMe = clientObj.IsFollowedByMe;
		microBlogEntity.CanFollow = clientObj.CanFollow;
		microBlogEntity.LibraryName = clientObj.LibraryName;
		microBlogEntity.LibraryUri = MBUtilities.StringToUri(clientObj.LibraryUri);
		microBlogEntity.PersonalURI = MBUtilities.StringToUri(clientObj.PersonalURI);
		microBlogEntity.PictureURI = MBUtilities.StringToUri(clientObj.PictureURI);
		microBlogEntity.Status = (SPMicrofeedStatusCode)clientObj.Status;
		return microBlogEntity;
	}

	internal static bool IsRemoteUPA(SPServiceContext serviceContext, MicroBlogEntity entity)
	{
		if (entity.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			if (serviceContext == null)
			{
				throw new ArgumentNullException("serviceContext");
			}
			string mySiteHostWebUrl = MBUtilities.GetMySiteHostWebUrl(serviceContext, entity.PartitionID);
			GlobalPersonalSitesListSyncedListLoader globalPersonalSitesListSyncedListLoader = GlobalPersonalSitesListSyncedListLoader.Get(serviceContext);
			string globalPersonalSiteUrlForUser = globalPersonalSitesListSyncedListLoader.GetGlobalPersonalSiteUrlForUser(entity.IsSelf, entity.AccountName);
			if (string.IsNullOrWhiteSpace(globalPersonalSiteUrlForUser))
			{
				return false;
			}
			Uri uri = new Uri(UrlUtility.EnsureNoTrailingSlash(globalPersonalSiteUrlForUser));
			Uri uri2 = new Uri(UrlUtility.EnsureNoTrailingSlash(mySiteHostWebUrl));
			if (UrlUtility.EquivalentUris(uri, uri2))
			{
				return false;
			}
			return true;
		}
		return false;
	}

	internal void SetPartitionID(Guid partitionID)
	{
		PartitionID = partitionID;
		Identifier = MBUtilities.EntityIdentifier(this);
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity FeedCacheEntity()
	{
		if (IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && PersonalURI == null)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidFeedCacheEntity_UserMissingURI);
		}
		return new Microsoft.Office.Server.FeedCache.FeedCacheEntity((Microsoft.Office.Server.FeedCache.FeedCacheEntityType)EntityType, SiteID, WebID, ListID, UniqueID, MBUtilities.UriToString(PersonalURI), PartitionID);
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntity FeedCacheEntity(FollowedItem followedContent, Guid partitionID)
	{
		FollowedItemType followedItemType = followedContent.ItemType;
		if (followedItemType == FollowedItemType.Unknown)
		{
			_ = followedContent.UniqueId;
			followedItemType = ((!(Guid.Empty == followedContent.UniqueId)) ? FollowedItemType.Document : FollowedItemType.Site);
		}
		switch (followedItemType)
		{
		case FollowedItemType.Document:
			return new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Document, followedContent.SiteId, followedContent.WebId, Guid.Empty, followedContent.UniqueId, MBUtilities.UriToString(followedContent.Url), partitionID);
		case FollowedItemType.Site:
			return new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site, followedContent.SiteId, followedContent.WebId, followedContent.ListId, Guid.Empty, MBUtilities.UriToString(followedContent.Url), partitionID);
		default:
			ULS.SendTraceTag(1419336u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.FeedCacheEntity: Exception processing FeedCacheEntity - Unsupported FollowedItemType: [{0}]", followedContent.ItemType.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorInvalidFollowedItemType);
		}
	}

	internal SPMicrofeedStatusCode FeedIdentifierHelper(UserProfile userProfile, string profileSource, ref string siteUrl, ref string entityIdentifier)
	{
		try
		{
			ULS.SendTraceTag(1122579u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogEntity.FeedIdentifierHelper: Get Feed Identifier using {0} UserProfile", profileSource.ToString());
			if (UserCapabilities.HasFlag(PersonalSiteCapabilities.Social))
			{
				using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
				SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(userProfile.PersonalUrl.AbsoluteUri, elevated: false);
				userProfile.UpdateFeedIdentifier(web);
				if (MBUtilities.FeedIdentifier(userProfile.FeedIdentifier, ref siteUrl, ref entityIdentifier))
				{
					return SPMicrofeedStatusCode.Success;
				}
				ULS.SendTraceTag(1122580u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.FeedIdentifierHelper: Invalid FeedIdentifer from {0} UserProfile", profileSource.ToString());
			}
			else
			{
				ULS.SendTraceTag(1122581u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogEntity.FeedIdentifierHelper: No PersonalSite found from {0} UserProfile", profileSource.ToString());
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1122582u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.FeedIdentifierHelper: Exception processing {0} UserProfile: [{1}]", profileSource.ToString(), ex.ToString());
		}
		return SPMicrofeedStatusCode.ServerError;
	}

	internal void SetStatusWithPostContent(string content, string postId, bool isNewStatus)
	{
		if (isNewStatus)
		{
			if (string.IsNullOrWhiteSpace(content))
			{
				return;
			}
			if (content.Length > 512)
			{
				content = content.Substring(0, 511) + '…';
			}
		}
		if (currentUserProfile == null)
		{
			return;
		}
		try
		{
			string lastPostId = null;
			if (isNewStatus)
			{
				lastPostId = postId;
			}
			else if (postId != m_FeedProps.GetLastPostId())
			{
				return;
			}
			if (currentUserProfile.Properties.GetPropertyByName("SPS-StatusNotes") != null)
			{
				currentUserProfile.GetProfileValueCollection("SPS-StatusNotes").Value = content;
				currentUserProfile.Commit();
			}
			m_FeedProps.SetLastPostId(lastPostId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1578248u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.SetStatusWithPostContent: UserProfile [{0}], Exception [{1}].", currentUserProfile.AccountName, ex.ToString());
		}
	}

	internal static bool IsNullOrPlaceholder(MicroBlogEntity mbEntity)
	{
		if (mbEntity == null)
		{
			ULS.SendTraceTag(8754065u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "@mention User Entity is null");
			return true;
		}
		if (mbEntity.Status == SPMicrofeedStatusCode.InterimPlaceholderEntity)
		{
			ULS.SendTraceTag(8754066u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "@mention User Entity is interim place holder entity");
			return true;
		}
		return false;
	}

	internal static bool HasPersistedPubfeed(MicroBlogEntity mbEntity)
	{
		if (!IsNullOrPlaceholder(mbEntity))
		{
			if (mbEntity.m_HasPersistedPubFeed.HasValue)
			{
				return mbEntity.m_HasPersistedPubFeed.Value;
			}
			if (mbEntity.IsDocument(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
			{
				mbEntity.m_HasPersistedPubFeed = false;
				return false;
			}
			if (mbEntity.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && mbEntity.Profile != null && mbEntity.UserCapabilities.HasFlag(PersonalSiteCapabilities.Social))
			{
				return true;
			}
			if (mbEntity.PersonalURI != null)
			{
				mbEntity.m_HasPersistedPubFeed = true;
				return true;
			}
			if (mbEntity.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
			{
				using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
				SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(mbEntity.SiteID, mbEntity.WebID, elevated: false);
				if (web.ID == mbEntity.WebID)
				{
					try
					{
						SPList publishedList = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetPublishedList(web.Url, web);
						if (publishedList != null)
						{
							mbEntity.PersonalURI = MBUtilities.StringToUri(web.Url);
							mbEntity.m_HasPersistedPubFeed = true;
							return true;
						}
						ULS.SendTraceTag(2373279u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.HasPersistedPubfeed: PublishedList not found, AccountName = {0}, webUrl = {1}.", mbEntity.AccountName, web.Url);
					}
					catch (Exception ex)
					{
						mbEntity.m_HasPersistedPubFeed = false;
						ULS.SendTraceTag(2373280u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity.HasPersistedPubfeedexception: mbEntity.AccountName = {0}, {1}", mbEntity.AccountName, ex.ToString());
						return false;
					}
				}
				else
				{
					ULS.SendTraceTag(2373281u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity.HasPersistedPubfeed: web.ID ({0}) != mbEntity.WebID ({1}), AccountName = {2}", web.ID.ToString(), mbEntity.WebID.ToString(), mbEntity.AccountName);
				}
			}
			else
			{
				ULS.SendTraceTag(2373282u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity.HasPersistedPubfeed: mbEntity.EntityType is {0}, AccountName = {1}.", mbEntity.EntityType.ToString(), mbEntity.AccountName);
			}
		}
		else if (mbEntity == null)
		{
			ULS.SendTraceTag(2373312u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity.HasPersistedPubfeed: mbEntity is IsNull.");
		}
		else
		{
			ULS.SendTraceTag(2373313u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity.HasPersistedPubfeed: mbEntity is a Placeholder, AccountName = {0}.", mbEntity.AccountName);
		}
		return false;
	}

	internal static int MaxParticipantListSize(MicroBlogEntity mbEntity)
	{
		if (IsNullOrPlaceholder(mbEntity))
		{
			return Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFeedCacheLikers;
		}
		if (!HasPersistedPubfeed(mbEntity))
		{
			return Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFeedCacheLikers;
		}
		if (mbEntity.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxSitePostLikers;
		}
		return Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxLikersInResponse;
	}

	internal bool IsType(MicroBlogEntityType type, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		if (EntityType == type)
		{
			return true;
		}
		if (onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No)
		{
			return false;
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.UnexpectedEntityType);
	}

	internal bool IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		return IsType(MicroBlogEntityType.User, onFail);
	}

	internal bool IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		if (IsDocument(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) || IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return true;
		}
		if (onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No)
		{
			return false;
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.UnexpectedEntityType);
	}

	internal bool IsDocument(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		return IsType(MicroBlogEntityType.Document, onFail);
	}

	internal bool IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		return IsType(MicroBlogEntityType.Site, onFail);
	}

	internal bool IsTag(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		return IsType(MicroBlogEntityType.Tag, onFail);
	}

	internal bool IsCompanyFeedTag()
	{
		if (IsTag(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return UniqueID == Microsoft.Office.Server.Microfeed.MicrofeedConstants.CompanyFeedTagGuid;
		}
		return false;
	}

	internal bool IsValid(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		switch (EntityType)
		{
		case MicroBlogEntityType.Document:
			return true;
		case MicroBlogEntityType.Site:
			return true;
		case MicroBlogEntityType.User:
			return true;
		case MicroBlogEntityType.Tag:
			return true;
		default:
			if (onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No)
			{
				return false;
			}
			throw new MicrofeedException(SPMicrofeedStatusCode.UnexpectedEntityType);
		}
	}

	internal bool IsIdentifierEmptyOrPlaceholder()
	{
		if (!string.IsNullOrWhiteSpace(Identifier))
		{
			return Identifier == SPMicrofeedStatusCode.InterimPlaceholderEntity.ToString();
		}
		return true;
	}

	internal Microsoft.Office.Server.Microfeed.MicroBlogList GetPublishedFeed()
	{
		return new Microsoft.Office.Server.Microfeed.MicroBlogList(this);
	}

	internal Microsoft.Office.Server.Microfeed.MicroBlogFeedCache GetConsolidatedFeed(MicroBlogEntity feedViewer = null, SPServiceContext context = null)
	{
		return new Microsoft.Office.Server.Microfeed.MicroBlogFeedCache(this, feedViewer, context);
	}

	internal SPMicrofeedStatusCode GetPersonalSiteNotFoundCodeEx()
	{
		PersonalSiteInstantiationState personalSiteInstantiationState = currentUserProfile.PersonalSiteInstantiationState;
		ULS.SendTraceTag(2418637u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "FeedsWebPart: PersonalSiteInstantiationState for accountName {0} fetched is {1}", AccountName, personalSiteInstantiationState.ToString());
		if (UserProfile.IsInstantiationStateError(personalSiteInstantiationState))
		{
			return SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreateError;
		}
		if (UserProfile.IsInstantiationStatePermissions(personalSiteInstantiationState))
		{
			return SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreateNoPermissions;
		}
		return SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreate;
	}

	private static bool IsSameServer(Uri a, Uri b)
	{
		return string.Compare(MBUtilities.GetServerUrl(a), MBUtilities.GetServerUrl(b), StringComparison.OrdinalIgnoreCase) == 0;
	}

	internal bool IsCurrentFarm(Microsoft.Office.Server.Microfeed.SPMicrofeedContext currentContext)
	{
		if (PersonalURI == null || currentContext.MySiteHostUrl == null)
		{
			return true;
		}
		return MBUtilities.IsSameServer(currentContext.MySiteHostUrl, PersonalURI);
	}

	internal bool IsSameFarm(MicroBlogEntity otherUser)
	{
		if (PersonalURI == null || otherUser.PersonalURI == null)
		{
			return true;
		}
		return MBUtilities.IsSameServer(PersonalURI, otherUser.PersonalURI);
	}

	internal SPSite Site(bool elevated = false)
	{
		if (Status == SPMicrofeedStatusCode.Success)
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier sPMicrofeedStoreIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(this);
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				return Microsoft.Office.Server.UserProfiles.SPSocialWebCache.GetSite(sPMicrofeedStoreIdentifier.SiteId, elevated);
			}
		}
		return null;
	}

	internal void SetPropertiesFromUserData(string mySiteHost, Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		if (Status == SPMicrofeedStatusCode.InterimPlaceholderEntity)
		{
			Status = SPMicrofeedStatusCode.InvalidFeedCacheEntity_UserMissingURI;
		}
		DisplayName = userData.PreferredName;
		AccountName = userData.NTName;
		EntityURI = MBUtilities.StringToUri(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetUserProfileURL(mySiteHost, "?accountname=", AccountName));
		PartitionID = userData.PartitionID;
		RecordID = userData.RecordID;
		Email = userData.Email;
		LatestPost = userData.StatusNote ?? string.Empty;
		if (string.IsNullOrWhiteSpace(LatestPost) || LatestPost.Equals("5E9079CA-7072-4E9D-9846-30FE8743FE6B", StringComparison.OrdinalIgnoreCase))
		{
			LatestPost = string.Empty;
		}
		Title = userData.Title ?? string.Empty;
		PictureURI = GetPictureUri(userData);
		EmailOptIn = userData.EmailOptin;
		UserCapabilities = (PersonalSiteCapabilities)userData.PersonalSiteCapabilities;
		m_HasPersistedPubFeed = UserCapabilities.HasFlag(PersonalSiteCapabilities.Social);
		UniqueID = userData.UserID;
		try
		{
			SID = new SecurityIdentifier(userData.SID, 0).ToString();
		}
		catch (Exception ex)
		{
			SID = "1";
			ULS.SendTraceTag(1664777u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MicroBlogEntity.Constructor: Invalid SID - defaulting to SID_Unknown: {0}", ex.ToString());
		}
		if (!string.IsNullOrWhiteSpace(userData.FeedIdentifier))
		{
			string siteUrl = null;
			string entityIdentifier = null;
			if (MBUtilities.FeedIdentifier(userData.FeedIdentifier, ref siteUrl, ref entityIdentifier))
			{
				SetPropertiesAfterValidFeedIentifierFound(siteUrl, entityIdentifier, mySiteHost, (Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions)userData.FeedPrivacyActivity, UserCapabilities);
			}
		}
	}

	internal void SetPropertiesFromUserProfile(UserProfile userProfile)
	{
		if (Status == SPMicrofeedStatusCode.InterimPlaceholderEntity)
		{
			Status = SPMicrofeedStatusCode.InvalidFeedCacheEntity_UserMissingURI;
		}
		DisplayName = userProfile.DisplayName;
		EntityURI = userProfile.PublicUrl;
		PartitionID = userProfile.PartitionID;
		RecordID = userProfile.RecordId;
		Email = (string)userProfile["WorkEmail"].Value;
		if (userProfile.Properties.GetPropertyByName("SPS-StatusNotes") != null)
		{
			LatestPost = (string)userProfile["SPS-StatusNotes"].Value;
			if (string.IsNullOrWhiteSpace(LatestPost) || LatestPost.Equals("5E9079CA-7072-4E9D-9846-30FE8743FE6B", StringComparison.OrdinalIgnoreCase))
			{
				LatestPost = string.Empty;
			}
		}
		Title = (string)userProfile["Title"].Value;
		PictureURI = GetPictureUri(userProfile);
		AccountName = userProfile.AccountName;
		EmailOptIn = userProfile.EmailOptin;
		UserCapabilities = userProfile.PersonalSiteCapabilities;
		m_HasPersistedPubFeed = UserCapabilities.HasFlag(PersonalSiteCapabilities.Social);
		UniqueID = userProfile.ID;
		try
		{
			SID = new SecurityIdentifier(userProfile.BinaryID, 0).ToString();
		}
		catch (Exception ex)
		{
			SID = "1";
			ULS.SendTraceTag(2377420u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MicroBlogEntity.Constructor: Invalid SID - defaulting to SID_Unknown: {0}", ex.ToString());
		}
		Identifier = "";
		if (!string.IsNullOrWhiteSpace(userProfile.FeedIdentifier))
		{
			string siteUrl = null;
			string entityIdentifier = null;
			if (MBUtilities.FeedIdentifier(userProfile.FeedIdentifier, ref siteUrl, ref entityIdentifier))
			{
				SetPropertiesAfterValidFeedIdentifierFound(siteUrl, userProfile, entityIdentifier);
			}
		}
	}

	private static Uri GetPictureUri(Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
		{
			return MBUtilities.StringToUri(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetValidatedPictureUrlWithParameters(userData.PictureUrl, userData.PictureTimestamp, userData.PicturePlaceholderState));
		}
		return MBUtilities.StringToUri(userData.PictureUrl);
	}

	private static Uri GetPictureUri(UserProfile userProfile)
	{
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
		{
			return MBUtilities.StringToUri(userProfile.ValidatedPictureUrlWithParameters);
		}
		return MBUtilities.StringToUri((string)userProfile["PictureURL"].Value);
	}

	private void SetPropertiesAfterValidFeedIdentifierFound(string mySiteUri, UserProfile userProfile, string identifier)
	{
		SetPropertiesAfterValidFeedIentifierFound(mySiteUri, identifier, userProfile.UserProfileManager.MySiteHostUrl, userProfile.FeedPrivacyActivity, userProfile.PersonalSiteCapabilities);
	}

	private void SetPropertiesAfterValidFeedIentifierFound(string mySiteUri, string identifier, string mySiteHostUrl, Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions FeedPrivacyActivity, PersonalSiteCapabilities capabilities)
	{
		PersonalURI = MBUtilities.StringToUri(mySiteUri);
		MySiteHostUrl = mySiteHostUrl;
		IsFeedActivityPublic = FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.All);
		UserCapabilities = capabilities;
		MicroBlogEntityType EntityType = MicroBlogEntityType.None;
		Guid SiteID = Guid.Empty;
		Guid WebID = Guid.Empty;
		Guid PartitionID = Guid.Empty;
		Guid UniqueID = Guid.Empty;
		if (MBUtilities.EntityGuidsFromIdentifier(identifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
		{
			this.SiteID = SiteID;
			this.WebID = WebID;
			ListID = UniqueID;
			Identifier = MBUtilities.EntityIdentifier(this);
			if (UserCapabilities.HasFlag(PersonalSiteCapabilities.Social))
			{
				m_HasPersistedPubFeed = true;
			}
		}
	}

	internal void SetCanFollow(MicroBlogEntity CurrentUser)
	{
		if (CurrentUser.Profile == null || CurrentUser.UserCapabilities.HasFlag(PersonalSiteCapabilities.Guest) || IsSelf)
		{
			CanFollow = false;
		}
		else if (HasPersistedPubfeed(CurrentUser) || EntityType == MicroBlogEntityType.User || EntityType == MicroBlogEntityType.Tag)
		{
			CanFollow = true;
		}
		else
		{
			CanFollow = false;
		}
	}

	internal void SetPropertiesFromEntityData(Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData entityData)
	{
		DisplayName = entityData.DisplayName;
		Description = entityData.Description;
		EntityType = (MicroBlogEntityType)entityData.EntityType;
		Identifier = entityData.Identifier;
		LibraryName = entityData.LibraryName;
		SiteID = new Guid(entityData.SiteID);
		WebID = new Guid(entityData.WebID);
		PartitionID = new Guid(entityData.PartitionID);
		UniqueID = new Guid(entityData.UniqueID);
		SID = (string.IsNullOrWhiteSpace(entityData.Sid) ? "1" : entityData.Sid);
		PictureURI = MBUtilities.StringToUri(entityData.PictureURI);
		PersonalURI = MBUtilities.StringToUri(entityData.PersonalURI);
		EntityURI = MBUtilities.StringToUri(entityData.EntityURI);
		LibraryUri = MBUtilities.StringToUri(entityData.LibraryUri);
		Status = SPMicrofeedStatusCode.Success;
	}

	internal void UpdateTagPlaceholder(string displayText, Guid termId, MicroBlogEntity currentUser)
	{
		DisplayName = displayText;
		SetTagURI(displayText, termId, currentUser);
	}

	internal void SetTagURI(string displayText, Guid termId, MicroBlogEntity currentUser)
	{
		if (!string.IsNullOrEmpty(currentUser.TagProfileUrl) && !string.IsNullOrEmpty(displayText))
		{
			EntityURI = new Uri(MBUtilities.ComposeTagProfileUrl(currentUser.TagProfileUrl, termId));
			PersonalURI = EntityURI;
		}
		else
		{
			EntityURI = null;
		}
		if (!string.IsNullOrEmpty(displayText))
		{
			Status = SPMicrofeedStatusCode.Success;
		}
		else
		{
			Status = SPMicrofeedStatusCode.InterimPlaceholderEntity;
		}
		MySiteHostUrl = currentUser.MySiteHostUrl;
	}

	internal bool IsCurrentUser()
	{
		return UserDictionary != null;
	}

	internal bool SetCurrentUser(SPMicrofeedManager manager, Microsoft.Office.Server.Microfeed.SocialAdminCapability socialAdminCapability, bool isFullProfile)
	{
		if (manager == null)
		{
			return false;
		}
		if (manager.CurrentUser != this)
		{
			return false;
		}
		if (UserDictionary == null)
		{
			UserDictionary = new Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary(this);
		}
		if (PostDefinitionManager == null)
		{
			PostDefinitionManager = new SPMFPDManager(ServiceContext);
		}
		if (socialAdminCapability != Microsoft.Office.Server.Microfeed.SocialAdminCapability.SkipAdminCheck && IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(ServiceContext);
			if (proxy != null)
			{
				IsAdmin = proxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData);
				Microsoft.Office.Server.Microfeed.MicroBlogLimits.SetLimitsFromUPA(proxy);
			}
		}
		if (AggregratedCacheEntries == null)
		{
			AggregratedCacheEntries = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
		}
		m_IsFullProfile = isFullProfile;
		return true;
	}

	internal void EnsureProfileIsFullIfCurrentUser()
	{
		if (!m_IsFullProfile && IsCurrentUser() && IsSelf)
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(SPServiceContext.Current);
			profileLoader.LoadFullProfile = true;
			currentUserProfile = profileLoader.GetUserProfile();
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SiteFeedRTsReduction))
			{
				SetPropertiesFromUserProfile(currentUserProfile);
			}
			m_IsFullProfile = true;
		}
	}

	internal bool AddCacheEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		try
		{
			if (AggregratedCacheEntries != null && entity != null && entry != null)
			{
				AggregratedCacheEntries.Add(entity, entry);
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1975255u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.AddCacheEntry() : {0}", ex.ToString());
		}
		ULS.SendTraceTag(1975256u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogFeedCache.AddCacheEntry() : FeedCache.AddCacheEntry returned false");
		return false;
	}

	internal SPMicrofeedStatusCode SubmitCacheEntries()
	{
		try
		{
			if (AggregratedCacheEntries != null)
			{
				Microsoft.Office.Server.Microfeed.MicroBlogFeedCache microBlogFeedCache = new Microsoft.Office.Server.Microfeed.MicroBlogFeedCache(this);
				if (microBlogFeedCache.Commit(AggregratedCacheEntries))
				{
					return SPMicrofeedStatusCode.Success;
				}
				ULS.SendTraceTag(1975257u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.SubmitCacheEntries() : Unable to Commit to FeedCache.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1975258u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.SubmitCacheEntries() : {0}", ex.ToString());
		}
		return SPMicrofeedStatusCode.MicroBlogPost_Error_PublishingToCache;
	}

	private Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer CreateSecurityTrimmer(bool SecurityTrimCacheOnly = false)
	{
		if (SecurityTrimCacheOnly)
		{
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer(this, SecurityTrimCacheOnly);
		}
		if (IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && IsSelf)
		{
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer(this);
		}
		return null;
	}

	internal void SecurityTrimMicroFeed(List<SPMicrofeedThread> mbThreads, SPMicrofeedRetrievalOptions retrievalOptions)
	{
		try
		{
			if (SecurityTrimmer == null)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorSecurityTrimmer, "No Security Trimmer found ");
			}
			SecurityTrimmer.SecurityTrimMicroFeed(mbThreads, retrievalOptions);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2115204u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.AddUriToSecurityTrimAccessCache: Exception: {0}", ex.ToString());
			throw;
		}
	}

	internal bool AddUriToSecurityTrimAccessCache(Uri TrimmableURI)
	{
		bool flag = false;
		try
		{
			bool securityTrimCacheOnly = true;
			Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer sPMicrofeedSecurityTrimmer = CreateSecurityTrimmer(securityTrimCacheOnly);
			sPMicrofeedSecurityTrimmer.AddExternallyApprovedUriToCache(TrimmableURI);
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2115205u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.AddUriToSecurityTrimAccessCache: Exception: {0}", ex.ToString());
			return false;
		}
	}

	internal void IncrementUnreadMentionsCount()
	{
		if (m_FeedProps != null)
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				sPMicrofeedStoreContextWrapper.Store.IncrementUnreadAtMentionCount(AccountName);
				return;
			}
		}
		ULS.SendTraceTag(1713486u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.IncrementUnreadMentionsCount called for non current user");
	}

	internal SPMicrofeedStatusCode ResetUnreadMentionsCount()
	{
		if (m_FeedProps != null)
		{
			m_FeedProps.ResetUnreadMentionsCount();
		}
		else
		{
			ULS.SendTraceTag(1713488u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.ResetUnreadMentionsCount called for non current user");
		}
		return SPMicrofeedStatusCode.Success;
	}

	internal bool IsLikedPost(string postIdentifier)
	{
		if (m_FeedProps != null)
		{
			using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.CurrentOrThrow.AllowRecursionScope())
			{
				return m_FeedProps.IsLikedPost(postIdentifier);
			}
		}
		ULS.SendTraceTag(2364425u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.PostIsInLikedList called for non current user");
		return false;
	}

	internal void SetLikedPost(string postIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation operation)
	{
		if (m_FeedProps != null)
		{
			try
			{
				using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.CurrentOrThrow.AllowRecursionScope())
				{
					using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
					{
						Microsoft.Office.Server.Microfeed.SPMicrofeedStore.SetPostLikeStatus(Profile, postIdentifier, operation == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like);
						return;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2461783u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.AddPostToLikedList failed. Exception: " + ex.ToString());
				return;
			}
		}
		ULS.SendTraceTag(2364426u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.AddPostToLikedList called for non current user");
	}

	internal bool EnsureSocialDataAvailable()
	{
		if (!SocialDataAvailable && IsSelf)
		{
			EnsureFollowDataLoadedForEntityType(MicroBlogEntityType.Document);
			if (Profile.MySiteHostLayoutsFolder == null)
			{
				ULS.SendTraceTag(1975259u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.EnsureSocialDataAvailable: Profile.MySiteHostLayoutsFolder is null");
				FollowedContentURI = Profile.FollowedContent.FollowedDocumentsUrl;
			}
			else
			{
				FollowedContentURI = new Uri(UrlUtility.EnsureTrailingSlash(Profile.MySiteHostLayoutsFolder) + "MySite.aspx?MySiteRedirect=FollowedDocuments");
			}
			SocialDataAvailable = true;
		}
		return SocialDataAvailable;
	}

	internal List<MicroBlogEntity> GetFollowedSitesWithFeeds()
	{
		using (new SPMonitoredScope("GetFollowedSitesWithFeeds( " + AccountName + " )"))
		{
			List<MicroBlogEntity> list = new List<MicroBlogEntity>();
			if (!IsCurrentUser())
			{
				ULS.SendTraceTag(2146451u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.GetFollowedSitesWithFeeds called for non current user");
				return list;
			}
			if (IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && EnsureSocialDataAvailable())
			{
				MicroBlogEntity microBlogEntity = null;
				foreach (string followedSitesWithFeed in m_FeedProps.GetFollowedSitesWithFeeds())
				{
					if (!string.IsNullOrWhiteSpace(followedSitesWithFeed))
					{
						microBlogEntity = UserDictionary.MBEntityFromEntityIdentifier(followedSitesWithFeed);
						list.Add(microBlogEntity);
					}
				}
			}
			return list;
		}
	}

	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> GetFollowedEntities(Microsoft.Office.Server.FeedCache.FeedCacheEntityType requestedTypes = Microsoft.Office.Server.FeedCache.FeedCacheEntityType.DefaultFollowedTypes)
	{
		using (new SPMonitoredScope("GetFollowedEntities( " + AccountName + " )"))
		{
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
			if (!IsCurrentUser())
			{
				ULS.SendTraceTag(1050138u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogEntity.GetFollowedEntities called for non current user");
				return list;
			}
			Microsoft.Office.Server.FeedCache.FeedCacheEntity item = FeedCacheEntity();
			list.Add(item);
			if (IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && EnsureSocialDataAvailable())
			{
				foreach (string allFollowedEntity in m_FeedProps.GetAllFollowedEntities(requestedTypes))
				{
					if (!string.IsNullOrWhiteSpace(allFollowedEntity))
					{
						item = UserDictionary.MBEntityFromEntityIdentifier(allFollowedEntity).FeedCacheEntity();
						list.Add(item);
						ULS.SendTraceTag(6158239u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogEntity.GetFollowedEntities  Following: " + item.ParentWebUrl.ToString());
					}
				}
			}
			return list;
		}
	}

	internal int FollowingCount()
	{
		if (m_FeedProps != null)
		{
			return m_FeedProps.GetFollowedCount();
		}
		return 0;
	}

	internal void EnsureFollowDataLoadedForEntityType(MicroBlogEntityType type)
	{
		if (m_FeedProps != null)
		{
			m_FeedProps.EnsureFollowedEntityInfoLoaded(type);
		}
	}

	public bool IsPublisher()
	{
		try
		{
			Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheForObject = MBUtilities.GetFeedCacheForObject(this);
			return feedCacheForObject.IsEntityActivelyFollowed(FeedCacheEntity());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1050139u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.IsPublisher: Exception:[{0}]", ex.ToString());
		}
		return false;
	}

	public bool MakePublisher()
	{
		try
		{
			Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheForObject = MBUtilities.GetFeedCacheForObject(this);
			return feedCacheForObject.NewEntityFollower(FeedCacheEntity());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1050140u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogEntity.MakePublisher: Exception:[{0}]", ex.ToString());
		}
		return false;
	}

	public static void MakePublisher(Guid PartitionID, FollowedItem[] followedItems)
	{
		bool flag = false;
		if (followedItems.Length != 0)
		{
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
			foreach (FollowedItem followedContent in followedItems)
			{
				list.Add(FeedCacheEntity(followedContent, PartitionID));
			}
			Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheForObject = MBUtilities.GetFeedCacheForObject(list[0]);
			if (!feedCacheForObject.RefreshFollowedEntities(list))
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorPublishingToCache);
			}
		}
	}

	public override string ToString()
	{
		return AccountName + " [" + Identifier + "]";
	}

	public override bool Equals(object obj)
	{
		if (!(obj is MicroBlogEntity microBlogEntity))
		{
			return false;
		}
		if (IsIdentifierEmptyOrPlaceholder() || microBlogEntity.IsIdentifierEmptyOrPlaceholder())
		{
			if (base.Equals(microBlogEntity))
			{
				return UniqueID == microBlogEntity.UniqueID;
			}
			return false;
		}
		if (base.Equals(obj))
		{
			return Identifier == microBlogEntity.Identifier;
		}
		return false;
	}

	public bool Equals(MicroBlogEntity p)
	{
		if (p == null)
		{
			return false;
		}
		if (IsIdentifierEmptyOrPlaceholder() || p.IsIdentifierEmptyOrPlaceholder())
		{
			if (base.Equals(p))
			{
				return UniqueID == p.UniqueID;
			}
			return false;
		}
		if (base.Equals(p))
		{
			return Identifier == p.Identifier;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return Identifier.GetHashCode();
	}

	public bool DecodedClaimsNameIs(string name)
	{
		string a = Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary.DecodeClaimsAccountName(AccountName);
		return string.Equals(a, name, StringComparison.OrdinalIgnoreCase);
	}

	public static bool operator ==(MicroBlogEntity a, MicroBlogEntity b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		if (a.IsIdentifierEmptyOrPlaceholder() || b.IsIdentifierEmptyOrPlaceholder())
		{
			return a.UniqueID == b.UniqueID;
		}
		return a.Identifier == b.Identifier;
	}

	public static bool operator !=(MicroBlogEntity a, MicroBlogEntity b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		if (a.IsIdentifierEmptyOrPlaceholder() || b.IsIdentifierEmptyOrPlaceholder())
		{
			return a.UniqueID != b.UniqueID;
		}
		return a.Identifier != b.Identifier;
	}

	internal string AskMeAboutUri(Guid termId, string askMeAbout)
	{
		return MBUtilities.GetAskMeAboutUrl(AccountName, DisplayName, termId, askMeAbout, MySiteHostUrl);
	}

	internal void ConvertToCurrentZone()
	{
		ConvertToZone(ServerApplication.CurrentUrlZone);
	}

	internal void ConvertToZone(SPUrlZone zone)
	{
		EntityURI = MBUtilities.DeserializeUrlFromStorage(EntityURI, zone);
		FollowedContentURI = MBUtilities.DeserializeUrlFromStorage(FollowedContentURI, zone);
		LibraryUri = MBUtilities.DeserializeUrlFromStorage(LibraryUri, zone);
		PersonalURI = MBUtilities.DeserializeUrlFromStorage(PersonalURI, zone);
		PictureURI = MBUtilities.DeserializeUrlFromStorage(PictureURI, zone);
		MySiteHostUrl = MBUtilities.DeserializeUrlFromStorage(MySiteHostUrl, zone);
	}
}
