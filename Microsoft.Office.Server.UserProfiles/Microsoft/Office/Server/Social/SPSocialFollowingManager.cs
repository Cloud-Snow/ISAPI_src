using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFollowingManager", ServerTypeId = "651F2511-B4A4-4C3D-8C12-B049C7F79D69")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSocialFollowingManager : Microsoft.Office.Server.Social.ISocialOperationManager
{
	private UserProfile m_UserProfile;

	private SPServiceContext m_ServiceContext;

	private SPMicrofeedManager m_MFManager;

	private Microsoft.Office.Server.UserProfiles.PeopleData m_PeopleData;

	[ClientCallableProperty(SetProperty = false)]
	public Uri FollowedDocumentsUri => this.InvokeWithExceptionTranslation("FollowedDocumentsUri", () => UserProfile.FollowedContent.FollowedDocumentsUrl);

	[ClientCallableProperty(SetProperty = false)]
	public Uri FollowedSitesUri => this.InvokeWithExceptionTranslation("FollowedSitesUri", () => UserProfile.FollowedContent.FollowedSitesUrl);

	private UserProfile UserProfile
	{
		get
		{
			if (m_UserProfile == null)
			{
				ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(m_ServiceContext);
				profileLoader.LoadFullProfile = true;
				m_UserProfile = profileLoader.GetUserProfile();
			}
			return m_UserProfile;
		}
	}

	private Microsoft.Office.Server.UserProfiles.PeopleData PeopleData
	{
		get
		{
			if (m_PeopleData == null)
			{
				m_PeopleData = Microsoft.Office.Server.UserProfiles.PeopleData.GetPeopleData(UserProfile);
			}
			return m_PeopleData;
		}
	}

	private SPMicrofeedManager MFManager
	{
		get
		{
			if (m_MFManager == null)
			{
				m_MFManager = new SPMicrofeedManager(UserProfile, m_ServiceContext);
			}
			return m_MFManager;
		}
	}

	private Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary MBEntityCache => MFManager.CurrentUser.UserDictionary;

	[ClientCallable]
	public SPSocialFollowingManager()
		: this(null, SPServiceContext.Current)
	{
	}

	public SPSocialFollowingManager(UserProfile profile)
		: this(profile, SPServiceContext.Current)
	{
	}

	public SPSocialFollowingManager(UserProfile profile, SPServiceContext context)
	{
		m_UserProfile = profile;
		m_ServiceContext = context;
	}

	[ClientCallable]
	public SPSocialFollowResult Follow(SPSocialActorInfo actor)
	{
		if (actor == null)
		{
			throw new ArgumentNullException("actor");
		}
		return this.InvokeWithExceptionTranslation("Follow", delegate
		{
			if (!string.IsNullOrEmpty(actor.Id))
			{
				MicroBlogEntity microBlogEntity = MBEntityCache.MBEntityFromEntityIdentifier(actor.Id, Microsoft.Office.Server.Microfeed.Lookup.Immediate, m_ServiceContext);
				switch (microBlogEntity.EntityType)
				{
				case MicroBlogEntityType.User:
					return FollowUser(microBlogEntity.AccountName);
				case MicroBlogEntityType.Document:
				case MicroBlogEntityType.Site:
					return FollowContent(microBlogEntity.PersonalURI);
				case MicroBlogEntityType.Tag:
					return FollowTag(Guid.Parse(microBlogEntity.AccountName));
				default:
					throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
				}
			}
			switch (actor.ActorType)
			{
			case SPSocialActorType.User:
				return FollowUser(actor.AccountName);
			case SPSocialActorType.Document:
			case SPSocialActorType.Site:
				return FollowContent(actor.ContentUri);
			case SPSocialActorType.Tag:
				return FollowTag(actor.TagGuid);
			default:
				throw new ArgumentOutOfRangeException("actor.ActorType");
			}
		});
	}

	[ClientCallable]
	public bool StopFollowing(SPSocialActorInfo actor)
	{
		if (actor == null)
		{
			throw new ArgumentNullException("actor");
		}
		return this.InvokeWithExceptionTranslation("StopFollowing", delegate
		{
			if (!string.IsNullOrEmpty(actor.Id))
			{
				MicroBlogEntity microBlogEntity = MBEntityCache.MBEntityFromEntityIdentifier(actor.Id, Microsoft.Office.Server.Microfeed.Lookup.Immediate, m_ServiceContext);
				switch (microBlogEntity.EntityType)
				{
				case MicroBlogEntityType.User:
					return StopFollowingUser(microBlogEntity.AccountName);
				case MicroBlogEntityType.Document:
				case MicroBlogEntityType.Site:
					return StopFollowingContent(microBlogEntity.PersonalURI);
				case MicroBlogEntityType.Tag:
					return StopFollowingTag(Guid.Parse(microBlogEntity.AccountName));
				default:
					throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
				}
			}
			switch (actor.ActorType)
			{
			case SPSocialActorType.User:
				return StopFollowingUser(actor.AccountName);
			case SPSocialActorType.Document:
			case SPSocialActorType.Site:
				return StopFollowingContent(actor.ContentUri);
			case SPSocialActorType.Tag:
				return StopFollowingTag(actor.TagGuid);
			default:
				throw new ArgumentOutOfRangeException("actor.ActorType");
			}
		});
	}

	[ClientCallable]
	public bool IsFollowed(SPSocialActorInfo actor)
	{
		if (actor == null)
		{
			throw new ArgumentNullException("actor");
		}
		return this.InvokeWithExceptionTranslation("IsFollowed", delegate
		{
			if (!string.IsNullOrEmpty(actor.Id))
			{
				MicroBlogEntity microBlogEntity = MBEntityCache.MBEntityFromEntityIdentifier(actor.Id, Microsoft.Office.Server.Microfeed.Lookup.Immediate, m_ServiceContext);
				switch (microBlogEntity.EntityType)
				{
				case MicroBlogEntityType.User:
					return IsUserFollowed(microBlogEntity.AccountName);
				case MicroBlogEntityType.Document:
				case MicroBlogEntityType.Site:
					return IsContentFollowed(microBlogEntity.PersonalURI);
				case MicroBlogEntityType.Tag:
					return IsTagFollowed(Guid.Parse(microBlogEntity.AccountName));
				default:
					throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
				}
			}
			switch (actor.ActorType)
			{
			case SPSocialActorType.User:
				return IsUserFollowed(actor.AccountName);
			case SPSocialActorType.Document:
			case SPSocialActorType.Site:
				return IsContentFollowed(actor.ContentUri);
			case SPSocialActorType.Tag:
				return IsTagFollowed(actor.TagGuid);
			default:
				throw new ArgumentOutOfRangeException("actor.ActorType");
			}
		});
	}

	[ClientCallable]
	public SPSocialActor[] GetFollowed(SPSocialActorTypes types)
	{
		return this.InvokeWithExceptionTranslation("GetFollowed", delegate
		{
			IEnumerable<SPSocialActor> enumerable = Enumerable.Empty<SPSocialActor>();
			if (types.HasFlag(SPSocialActorTypes.Users))
			{
				enumerable = enumerable.Concat(GetFollowedUsers());
			}
			if (types.HasFlag(SPSocialActorTypes.Documents) || types.HasFlag(SPSocialActorTypes.Sites))
			{
				enumerable = enumerable.Concat(GetFollowedContent(types));
			}
			if (types.HasFlag(SPSocialActorTypes.Tags))
			{
				enumerable = enumerable.Concat(GetFollowedTags());
			}
			return enumerable.ToArray();
		});
	}

	[ClientCallable]
	public int GetFollowedCount(SPSocialActorTypes types)
	{
		return Microsoft.Office.Server.Social.SPSocialUtil.InvokeWithExceptionTranslation(this, "GetFollowedCount", checked(delegate
		{
			int num = 0;
			if (types.HasFlag(SPSocialActorTypes.Users))
			{
				num += GetFollowedUserCount();
			}
			if (types.HasFlag(SPSocialActorTypes.Documents) || types.HasFlag(SPSocialActorTypes.Sites))
			{
				num += GetFollowedContentCount(types);
			}
			if (types.HasFlag(SPSocialActorTypes.Tags))
			{
				num += GetFollowedTagCount();
			}
			return num;
		}));
	}

	[ClientCallable]
	public SPSocialActor[] GetFollowers()
	{
		return this.InvokeWithExceptionTranslation("GetFollowers", delegate
		{
			List<UserProfile> followerProfileList = PeopleData.GetFollowerProfileList(UserProfile);
			return (followerProfileList == null || followerProfileList.Count < 1) ? new SPSocialActor[0] : followerProfileList.Select((UserProfile profile) => new SPSocialActor(MBEntityCache.Resolve(profile))).ToArray();
		});
	}

	[ClientCallable]
	public SPSocialActor[] GetSuggestions()
	{
		return this.InvokeWithExceptionTranslation("GetSuggestions", delegate
		{
			List<UserProfile> myFollowSuggestionProfileList = PeopleData.MyFollowSuggestionProfileList;
			return (myFollowSuggestionProfileList == null || myFollowSuggestionProfileList.Count < 1) ? new SPSocialActor[0] : myFollowSuggestionProfileList.Select((UserProfile profile) => new SPSocialActor(MBEntityCache.Resolve(profile))).ToArray();
		});
	}

	internal SPSocialFollowingManager(SPMicrofeedManager mfManager)
	{
		m_UserProfile = mfManager.CurrentUser.Profile;
		m_ServiceContext = mfManager.CurrentUser.ServiceContext;
		m_MFManager = mfManager;
	}

	private SPSocialFollowResult FollowUser(string accountName)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "accountName");
		}
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(UserProfile);
		UserProfile userProfile = new UserProfileManager(m_ServiceContext).GetUserProfile(accountName);
		ULS.SendTraceTag(3539611u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is trying to follow user: {2} ", UserProfile.ID, UserProfile.PartitionID, accountName);
		try
		{
			Privacy defaultPrivacy = Colleague.GetPolicy(UserProfile).DefaultPrivacy;
			UserProfile.Colleagues.Create(userProfile, ColleagueGroupType.General, StringResourceManager.GetString(LocStringId.QuickLinks_DefaultGroup_Text), isInWorkgroup: false, defaultPrivacy);
			ClearPeopleData();
		}
		catch (PrivacyItemExistsException)
		{
			ULS.SendTraceTag(3539612u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ]user is already following user: {2} ", UserProfile.ID, UserProfile.PartitionID, accountName);
			return SPSocialFollowResult.AlreadyFollowing;
		}
		catch (PrivacyItemLimitReachedException)
		{
			return SPSocialFollowResult.LimitReached;
		}
		catch (PrivacyItemDataException)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString(LocStringId.Exception_People_Following));
		}
		ULS.SendTraceTag(3539613u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is successfully following user: {2} ", UserProfile.ID, UserProfile.PartitionID, accountName);
		return SPSocialFollowResult.OK;
	}

	private bool StopFollowingUser(string accountName)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "accountName");
		}
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(UserProfile);
		UserProfile userProfile = new UserProfileManager(m_ServiceContext).GetUserProfile(accountName);
		ULS.SendTraceTag(3539614u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ]user is trying to stop follow user: {2} ", UserProfile.ID, UserProfile.PartitionID, accountName);
		Colleague colleague;
		try
		{
			colleague = ((!UserProfile.PrivacyItemLoader.ColleaguesLoaded()) ? UserProfile.PrivacyItemLoader.GetColleagueObject(userProfile.RecordId) : UserProfile.Colleagues[userProfile]);
		}
		catch (PrivacyItemNotFoundException)
		{
			return false;
		}
		try
		{
			colleague.Delete();
			ClearPeopleData();
		}
		catch (PrivacyItemDataException)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString(LocStringId.Exception_People_StopFollowing));
		}
		ULS.SendTraceTag(3539615u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent:  [ {0},{1} ] user successfully stopped following user: {2} ", UserProfile.ID, UserProfile.PartitionID, accountName);
		return true;
	}

	private bool IsUserFollowed(string accountName)
	{
		if (string.IsNullOrEmpty(accountName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "accountName");
		}
		UserProfile userProfile = new UserProfileManager(m_ServiceContext).GetUserProfile(accountName);
		return PeopleData.AmIFollowing(userProfile);
	}

	private IEnumerable<SPSocialActor> GetFollowedUsers()
	{
		List<UserProfile> list = null;
		try
		{
			list = PeopleData.GetFollowingProfileList(UserProfile);
		}
		catch (PrivacyItemDataException)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString(LocStringId.Exception_mylinks_cs30));
		}
		if (list != null && list.Count > 0)
		{
			return list.Select((UserProfile profile) => new SPSocialActor(MBEntityCache.AddFollowedColleague(profile)));
		}
		return Enumerable.Empty<SPSocialActor>();
	}

	private int GetFollowedUserCount()
	{
		try
		{
			return PeopleData.MyFollowingCount;
		}
		catch (PrivacyItemDataException)
		{
			throw new PrivacyItemDataException(StringResourceManager.GetString(LocStringId.Exception_mylinks_cs30));
		}
	}

	private SPSocialFollowResult FollowContent(Uri contentUri)
	{
		if (contentUri == null)
		{
			throw new ArgumentNullException("contentUri");
		}
		ULS.SendTraceTag(3539616u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is trying to follow content: {2} ", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
		FollowResult followResult = UserProfile.FollowedContent.Follow(contentUri, null);
		if (followResult == null)
		{
			ULS.SendTraceTag(2201301u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfile.FollowedContent.Follow() returned a null result");
			return SPSocialFollowResult.InternalError;
		}
		switch (followResult.ResultType)
		{
		case FollowResultType.Followed:
			ULS.SendTraceTag(3539617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is successfully following content: {2} ", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
			return SPSocialFollowResult.OK;
		case FollowResultType.Refollowed:
			ULS.SendTraceTag(3539618u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is already following content: {2} ", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
			return SPSocialFollowResult.AlreadyFollowing;
		case FollowResultType.HitFollowLimit:
			ULS.SendTraceTag(3539619u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is not successfully following content: {2}  as follow limit is reached", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
			return SPSocialFollowResult.LimitReached;
		default:
			ULS.SendTraceTag(2201302u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfile.FollowedContent.Follow(): Unexpected result code: {0}", followResult.ResultType);
			return SPSocialFollowResult.InternalError;
		}
	}

	private bool StopFollowingContent(Uri contentUri)
	{
		if (contentUri == null)
		{
			throw new ArgumentNullException("contentUri");
		}
		ULS.SendTraceTag(3539648u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is trying to stop follow content: {2} ", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
		try
		{
			UserProfile.FollowedContent.StopFollowing(contentUri);
		}
		catch (FollowedContentException ex)
		{
			if (ex.ErrorCode == 4)
			{
				return false;
			}
			throw;
		}
		ULS.SendTraceTag(3539649u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user successfully stopped following content: {2} ", UserProfile.ID, UserProfile.PartitionID, contentUri.ToString());
		return true;
	}

	private bool IsContentFollowed(Uri contentUri)
	{
		if (contentUri == null)
		{
			throw new ArgumentNullException("contentUri");
		}
		return UserProfile.FollowedContent.IsFollowed(contentUri);
	}

	private IEnumerable<SPSocialActor> GetFollowedContent(SPSocialActorTypes filter)
	{
		FollowedContentQueryOptions followedContentQueryOptions = FollowedContentQueryOptions.Hidden;
		if (filter.HasFlag(SPSocialActorTypes.Documents))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.Documents;
		}
		if (filter.HasFlag(SPSocialActorTypes.Sites))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.Sites;
		}
		if (!filter.HasFlag(SPSocialActorTypes.ExcludeContentWithoutFeeds))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.NonFeed;
		}
		FollowedItem[] items = UserProfile.FollowedContent.GetItems(followedContentQueryOptions, -1);
		if (items != null)
		{
			return items.Select((FollowedItem item) => new SPSocialActor(MBEntityCache.AddFollowedContent(item)));
		}
		return Enumerable.Empty<SPSocialActor>();
	}

	private int GetFollowedContentCount(SPSocialActorTypes filter)
	{
		FollowedContentQueryOptions followedContentQueryOptions = FollowedContentQueryOptions.Hidden;
		if (filter.HasFlag(SPSocialActorTypes.Documents))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.Documents;
		}
		if (filter.HasFlag(SPSocialActorTypes.Sites))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.Sites;
		}
		if (!filter.HasFlag(SPSocialActorTypes.ExcludeContentWithoutFeeds))
		{
			followedContentQueryOptions |= FollowedContentQueryOptions.NonFeed;
		}
		FollowedItem[] items = UserProfile.FollowedContent.GetItems(followedContentQueryOptions, -1);
		if (items == null)
		{
			return 0;
		}
		return items.Length;
	}

	private SPSocialFollowResult FollowTag(Guid tagGuid)
	{
		if (tagGuid == Guid.Empty)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "tagGuid");
		}
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(UserProfile);
		Term term = new TaxonomySession(m_ServiceContext).GetTerm(tagGuid);
		ULS.SendTraceTag(3539650u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is trying to follow tag: {2}", UserProfile.ID, UserProfile.PartitionID, tagGuid.ToString());
		if (term == null)
		{
			throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
		}
		if (UserProfile["SPS-HashTags"].AddTaxonomyTerm(term) < 0)
		{
			ULS.SendTraceTag(3539651u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is already following tag: {2}", UserProfile.ID, UserProfile.PartitionID, tagGuid.ToString());
			return SPSocialFollowResult.AlreadyFollowing;
		}
		UserProfile.Commit();
		ULS.SendTraceTag(3539652u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is successfully following tag: {2}", UserProfile.ID, UserProfile.PartitionID, tagGuid.ToString());
		return SPSocialFollowResult.OK;
	}

	private bool StopFollowingTag(Guid tagGuid)
	{
		if (tagGuid == Guid.Empty)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "tagGuid");
		}
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(UserProfile);
		Term term = new TaxonomySession(m_ServiceContext).GetTerm(tagGuid);
		ULS.SendTraceTag(3539653u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is trying to stop follow tag: {2}", UserProfile.ID, UserProfile.PartitionID, tagGuid.ToString());
		if (term == null)
		{
			throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
		}
		UserProfileValueCollection userProfileValueCollection = UserProfile["SPS-HashTags"];
		if (userProfileValueCollection.GetTaxonomyTermIds().Contains(term.Id))
		{
			userProfileValueCollection.RemoveTaxonomyTerm(term);
			UserProfile.Commit();
			ULS.SendTraceTag(3539654u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FeatureUsageEvent: [ {0},{1} ] user is successfully stopped following tag: {2}", UserProfile.ID, UserProfile.PartitionID, tagGuid.ToString());
			return true;
		}
		return false;
	}

	private bool IsTagFollowed(Guid tagGuid)
	{
		if (tagGuid == Guid.Empty)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "tagGuid");
		}
		return UserProfile["SPS-HashTags"].GetTaxonomyTermIds()?.Contains(tagGuid) ?? false;
	}

	private IEnumerable<SPSocialActor> GetFollowedTags()
	{
		Term[] taxonomyTerms = UserProfile["SPS-HashTags"].GetTaxonomyTerms();
		if (taxonomyTerms != null)
		{
			return taxonomyTerms.Select((Term term) => new SPSocialActor(MBEntityCache.AddFollowedTag(term.Id, term.Name)));
		}
		return Enumerable.Empty<SPSocialActor>();
	}

	private int GetFollowedTagCount()
	{
		Term[] taxonomyTerms = UserProfile["SPS-HashTags"].GetTaxonomyTerms();
		if (taxonomyTerms == null)
		{
			return 0;
		}
		return taxonomyTerms.Length;
	}

	private void ClearPeopleData()
	{
		if (m_PeopleData != null)
		{
			m_PeopleData.Clear();
		}
	}
}
