using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPost", ServerTypeId = "{BB37B132-06E5-4888-9A5C-9D9ECD7CC725}", ValueObject = true)]
[Obsolete("Please use SPSocialPost instead", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMicrofeedPost
{
	private const int SPExceptionSiteOutOfStorageErrorCode = -2130575282;

	private SPMicrofeedRetrievalOptions m_retOptions;

	private SPMicrofeedPostOptions m_postOptions;

	internal Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes Attributes;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList participantList;

	private int MaxPeopleListSize;

	[ClientCallableProperty(SetProperty = false)]
	public string ID { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string ReferenceID { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public MicroBlogType MicroBlogType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Content { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanLike { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanFollowUp { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanReply { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanDelete { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanLock { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool ILikeIt { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool Locked { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int PeopleCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string PostSource { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri PostSourceUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int ReplyCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime Created { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime Modified { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedLink MediaLink { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int AuthorIndex { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Title { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string BreadCrumb { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Footer { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanHaveAttachments { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool RenderPostAuthorImage { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool SmallImageSizePreferred { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string PostImageUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public List<int> LikersList { get; internal set; }

	internal MicroBlogEntity Author { get; set; }

	internal string AuthorID { get; set; }

	internal SPMicrofeedPost RefRoot { get; set; }

	internal SPMicrofeedPost RefReply { get; set; }

	internal SPMicrofeedPost RefReply2 { get; set; }

	internal int DefinitionId { get; private set; }

	internal SPMFPDefinition Definition { get; private set; }

	internal bool IgnorePost { get; private set; }

	internal Guid UniqueID { get; set; }

	internal int PostID { get; private set; }

	internal int RootPostID { get; private set; }

	internal Guid RootPostUniqueID { get; set; }

	internal bool NewPost { get; private set; }

	internal string PeopleList { get; private set; }

	internal MicroBlogEntity RootPostOwner { get; private set; }

	internal string RootPostOwnerID { get; set; }

	internal MicroBlogEntity CurrentUser { get; private set; }

	internal bool IsLikeable { get; private set; }

	internal bool IsRepliable { get; private set; }

	private bool CanDeleteBecauseAdmin { get; set; }

	internal bool ElevateToDelete
	{
		get
		{
			if (!CanDelete)
			{
				return CanDeleteBecauseAdmin;
			}
			return true;
		}
	}

	internal string RemoteLocation { get; set; }

	internal string EMailSubscribers { get; private set; }

	internal string EMailUnsubscribed { get; private set; }

	internal string SearchTitle { get; private set; }

	internal string SearchContent { get; private set; }

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection ContentDataCollection { get; set; }

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedOperations UpdateOperationType { get; set; }

	internal SPMicrofeedPost NewReply { get; set; }

	internal SPMicrofeedPost PostToDelete { get; set; }

	internal string PeopleListUserName { get; set; }

	internal SPMicrofeedPost RefPost { get; set; }

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList ParticipantList
	{
		get
		{
			if (participantList == null)
			{
				participantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(PeopleList);
			}
			return participantList;
		}
	}

	private SPMicrofeedPost(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.Microfeed.MicrofeedData post)
		: this(retOptions.CurrentUser)
	{
		MicroBlogType = (MicroBlogType)post.MicroBlogType;
		AuthorID = post.AuthorID;
		RootPostOwnerID = post.RootPostOwnerID;
		DefinitionId = post.DefinitionID;
		Definition = retOptions.CurrentUser.PostDefinitionManager.GetMicrofeedPostDefinition(DefinitionId);
		if (Definition != null)
		{
			m_retOptions = retOptions;
			if (AuthorID == CurrentUser.Identifier || string.Compare(AuthorID, CurrentUser.AccountName, StringComparison.OrdinalIgnoreCase) == 0)
			{
				Author = CurrentUser;
			}
			else
			{
				Author = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(AuthorID, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
			}
			RootPostOwner = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(RootPostOwnerID, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
			UpdateFromMicroFeedData(retOptions, post);
			SetPostImage();
			PostFillOperations();
		}
		else
		{
			IgnorePost = true;
		}
	}

	private void SetPostImage()
	{
		if (MicroBlogType == MicroBlogType.ReplyPost)
		{
			RenderPostAuthorImage = true;
			return;
		}
		PostImageUri = Definition.PostImageUri();
		if (!string.IsNullOrWhiteSpace(PostImageUri))
		{
			SmallImageSizePreferred = true;
			if (Uri.TryCreate(PostImageUri, UriKind.Absolute, out var _))
			{
				return;
			}
			SPContext current = SPContext.Current;
			if (current != null)
			{
				UriBuilder uriBuilder = new UriBuilder(current.Site.Url);
				if (!PostImageUri.StartsWith("/", StringComparison.Ordinal))
				{
					PostImageUri = "/_layouts/16/Images/" + PostImageUri;
				}
				uriBuilder.Path = PostImageUri;
				PostImageUri = uriBuilder.ToString();
			}
		}
		else
		{
			SmallImageSizePreferred = Definition.SmallImageSizePreferred;
		}
	}

	private void UpdateFromMicroFeedData(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.Microfeed.MicrofeedData post)
	{
		Created = post.Created.ToUniversalTime();
		Modified = post.Modified.ToUniversalTime();
		PostID = post.PostID;
		ReferenceID = post.ReferenceID;
		RemoteLocation = post.RemoteLocation;
		UniqueID = post.UniqueID;
		RootPostID = post.RootPostID;
		RootPostUniqueID = post.RootPostUniqueID;
		MicroBlogType = (MicroBlogType)post.MicroBlogType;
		PostSource = post.PostSource;
		PostSourceUri = MBUtilities.StringToUri(post.PostSourceUri, UriKind.RelativeOrAbsolute);
		Content = post.Content;
		Attributes = (Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes)post.Attributes;
		ReplyCount = post.ReplyCount;
		if (!retOptions.ContentOnly)
		{
			PeopleCount = post.PeopleCount;
			PeopleList = post.PeopleList;
			MediaLink = post.MediaLink;
			EMailSubscribers = post.EMailSubscribers;
			EMailUnsubscribed = post.EMailUnsubscribed;
		}
		if (RootPostOwner.EntityType == MicroBlogEntityType.User || RootPostOwner.EntityType == MicroBlogEntityType.Site)
		{
			if (MicroBlogType == MicroBlogType.RootPost && (retOptions.IncludedTypes & MicroBlogType.ReplyPost) != MicroBlogType.None)
			{
				RefRoot = UnwrapRef(retOptions, post.EntrySecondaryData1);
				RefReply = UnwrapRef(retOptions, post.EntrySecondaryData2);
			}
			else if ((retOptions.IncludedTypes & MicroBlogType.RefPosts) != MicroBlogType.None)
			{
				RefRoot = UnwrapRef(retOptions, post.EntrySecondaryData1);
				RefReply = UnwrapRef(retOptions, post.EntrySecondaryData2);
				if (CurrentUser != RootPostOwner || (retOptions.IsPublicView && MicroBlogType != MicroBlogType.RefMention))
				{
					if (RefRoot != null)
					{
						RefRoot.Content = null;
						RefRoot.MediaLink = null;
					}
					if (RefReply != null)
					{
						RefReply.Content = null;
						RefReply.MediaLink = null;
					}
				}
			}
		}
		else if (RootPostOwner.EntityType == MicroBlogEntityType.Document && !string.IsNullOrWhiteSpace((string)post.EntrySecondaryData1))
		{
			Author.SetPropertiesFromEntityData(Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData>.FromDcsString((string)post.EntrySecondaryData1));
		}
		if (!string.IsNullOrWhiteSpace(post.ContentData))
		{
			ContentDataCollection = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection>.FromDcsString(post.ContentData);
		}
	}

	internal static SPMicrofeedPost UnwrapRef(SPMicrofeedRetrievalOptions retOptions, object obj)
	{
		if (obj != null)
		{
			Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData = null;
			if (obj.GetType() == typeof(string))
			{
				microfeedData = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString((string)obj);
			}
			else if (obj.GetType() == typeof(Microsoft.Office.Server.Microfeed.MicrofeedData))
			{
				microfeedData = (Microsoft.Office.Server.Microfeed.MicrofeedData)obj;
			}
			if (microfeedData != null)
			{
				return new SPMicrofeedPost(retOptions, microfeedData);
			}
		}
		return null;
	}

	internal SPMicrofeedPost(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.FeedCache.FeedCacheEntry mbCacheEntry)
		: this(retOptions, Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString(mbCacheEntry.EntryData))
	{
		if (Author.EntityType != MicroBlogEntityType.User)
		{
			string authorDetails = mbCacheEntry.AuthorDetails;
			if (!string.IsNullOrWhiteSpace(authorDetails))
			{
				Author = retOptions.CurrentUser.UserDictionary.LookUpEntity(Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData>.FromDcsString(authorDetails));
				ID = MBUtilities.ToPostIdentifier(RootPostOwner, UniqueID, RootPostID, PostID);
				if (Author.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && CurrentUser.EntityType == MicroBlogEntityType.User)
				{
					Author.FollowedContentURI = CurrentUser.FollowedContentURI;
				}
			}
		}
		if ((MicroBlogType == MicroBlogType.RootPost && (retOptions.IncludedTypes & MicroBlogType.ReplyPost) != MicroBlogType.None) || (retOptions.IncludedTypes & MicroBlogType.RefPosts) != MicroBlogType.None)
		{
			RefRoot = UnwrapRef(retOptions, mbCacheEntry.EntrySecondaryData1);
			RefReply = UnwrapRef(retOptions, mbCacheEntry.EntrySecondaryData2);
			RefReply2 = UnwrapRef(retOptions, mbCacheEntry.EntrySecondaryData3);
		}
	}

	internal SPMicrofeedPost(SPMicrofeedThread mbThread, Microsoft.Office.Server.Microfeed.MicrofeedData post)
		: this(mbThread.RetrievalOptions, post)
	{
	}

	internal SPMicrofeedPost(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.Microfeed.SPMicrofeedData postData)
		: this(retOptions, new Microsoft.Office.Server.Microfeed.MicrofeedData(postData))
	{
	}

	internal SPMicrofeedPost(SPMicrofeedPostOptions mfPostOptions)
		: this(mfPostOptions.CurrentUser, mfPostOptions.PostType)
	{
		Definition = CurrentUser.PostDefinitionManager.GetMicrofeedPostDefinition(mfPostOptions.DefinitionName);
		if (!Definition.IsEnabled)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Definition_Disabled);
		}
		m_postOptions = mfPostOptions;
		Author = CurrentUser;
		AuthorID = string.Empty;
		if (Author != null)
		{
			AuthorID = ((Author.EntityType == MicroBlogEntityType.User) ? Author.AccountName : Author.Identifier);
		}
		RootPostOwner = mfPostOptions.ThreadOwner;
		RootPostOwnerID = string.Empty;
		if (RootPostOwner != null)
		{
			RootPostOwnerID = ((RootPostOwner.EntityType == MicroBlogEntityType.User) ? RootPostOwner.AccountName : RootPostOwner.Identifier);
		}
		Content = mfPostOptions.Content;
		PostSource = mfPostOptions.PostSource;
		PostSourceUri = mfPostOptions.PostSourceUri;
		NewPost = true;
		if (mfPostOptions.DefinitionName == "Microsoft.SharePoint.Microfeed.ReferenceTagPost")
		{
			Author = RootPostOwner;
		}
		DefinitionId = checked((int)Definition.DefinitionId);
		SetPostImage();
		if (mfPostOptions.PostType == MicroBlogType.ReplyPost)
		{
			RootPostID = mfPostOptions.RootPost.RootPostID;
			RootPostUniqueID = mfPostOptions.RootPost.RootPostUniqueID;
		}
		if (!Definition.PersistToPublishedFeed)
		{
			RootPostID = DefinitionId;
			PostID = DefinitionId;
			ID = MBUtilities.ToPostIdentifier(CurrentUser, UniqueID, RootPostID, PostID);
		}
		if (mfPostOptions.IsSecurityTrimmablePost())
		{
			ContentDataCollection.SetContentUri(mfPostOptions.ContentUri.AbsoluteUri);
			string text = "http://" + mfPostOptions.ContentUri.Host + "/";
			if (string.Compare(mfPostOptions.ContentUri.AbsoluteUri, text, StringComparison.CurrentCultureIgnoreCase) == 0 || string.Compare(mfPostOptions.ContentUri.AbsoluteUri, text.TrimEnd('/'), StringComparison.CurrentCultureIgnoreCase) == 0)
			{
				string text2 = Microsoft.Office.Server.Microfeed.MfDiagnostics.CaptureCallStack();
				ULS.SendTraceTag(2200479u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.SPMicrofeedPost Bad ContentURI on PostDef: [{0}] - Uri [{1}] - CallStack {2}", mfPostOptions.DefinitionName, mfPostOptions.ContentUri.AbsoluteUri, text2);
			}
		}
		else if (mfPostOptions.IsContentUri())
		{
			throw new ArgumentException("Unsupported use of ContentURI");
		}
		if (mfPostOptions.DataLinks != null)
		{
			foreach (SPMicrofeedDataLink dataLink in mfPostOptions.DataLinks)
			{
				ContentDataCollection.AddContentData(dataLink);
			}
		}
		if (mfPostOptions.MediaLink != null)
		{
			MediaLink = mfPostOptions.MediaLink;
		}
		InitializeAttributes();
	}

	private SPMicrofeedPost(MicroBlogEntity mbCurrentUser, MicroBlogType mbpType = MicroBlogType.None)
	{
		CurrentUser = mbCurrentUser;
		MicroBlogType = mbpType;
		Author = null;
		NewPost = false;
		RefRoot = null;
		RefReply = null;
		IgnorePost = false;
		ID = string.Empty;
		ReferenceID = string.Empty;
		UniqueID = Guid.NewGuid();
		PostID = 1;
		RootPostID = 1;
		RootPostUniqueID = UniqueID;
		Content = string.Empty;
		PostSource = string.Empty;
		PostSourceUri = null;
		Attributes = Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes.None;
		ReplyCount = 0;
		PeopleCount = 0;
		PeopleList = string.Empty;
		MediaLink = null;
		ContentDataCollection = new Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection();
		EMailSubscribers = string.Empty;
		EMailUnsubscribed = string.Empty;
		Created = DateTime.UtcNow;
		Modified = Created;
		DefinitionId = 0;
		Definition = null;
		LikersList = new List<int>();
		RenderPostAuthorImage = true;
		UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.None;
	}

	private SPMicrofeedPost()
	{
	}

	internal static SPMicrofeedPost ToServer(MicrofeedPost clientObj)
	{
		if (clientObj == null)
		{
			return null;
		}
		SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost();
		sPMicrofeedPost.AuthorIndex = clientObj.AuthorIndex;
		sPMicrofeedPost.BreadCrumb = clientObj.BreadCrumb;
		sPMicrofeedPost.CanDelete = clientObj.CanDelete;
		sPMicrofeedPost.CanHaveAttachments = clientObj.CanHaveAttachments;
		sPMicrofeedPost.CanLike = clientObj.CanLike;
		sPMicrofeedPost.CanFollowUp = clientObj.CanFollowUp;
		sPMicrofeedPost.CanLock = clientObj.CanLock;
		sPMicrofeedPost.CanReply = clientObj.CanReply;
		sPMicrofeedPost.Content = clientObj.Content;
		sPMicrofeedPost.Created = clientObj.Created;
		sPMicrofeedPost.Footer = clientObj.Footer;
		sPMicrofeedPost.ID = clientObj.ID;
		sPMicrofeedPost.ILikeIt = clientObj.ILikeIt;
		sPMicrofeedPost.LikersList = new List<int>(clientObj.LikersList);
		sPMicrofeedPost.Locked = clientObj.Locked;
		sPMicrofeedPost.MediaLink = SPMicrofeedLink.ToServer(clientObj.MediaLink);
		sPMicrofeedPost.MicroBlogType = (MicroBlogType)clientObj.MicroBlogType;
		sPMicrofeedPost.Modified = clientObj.Modified;
		sPMicrofeedPost.PeopleCount = clientObj.PeopleCount;
		sPMicrofeedPost.PostImageUri = clientObj.PostImageUri;
		sPMicrofeedPost.PostSource = clientObj.PostSource;
		sPMicrofeedPost.PostSourceUri = MBUtilities.StringToUri(clientObj.PostSourceUri, UriKind.RelativeOrAbsolute);
		sPMicrofeedPost.ReferenceID = clientObj.ReferenceID;
		sPMicrofeedPost.RenderPostAuthorImage = clientObj.RenderPostAuthorImage;
		sPMicrofeedPost.ReplyCount = clientObj.ReplyCount;
		sPMicrofeedPost.SmallImageSizePreferred = clientObj.SmallImageSizePreferred;
		sPMicrofeedPost.Title = clientObj.Title;
		return sPMicrofeedPost;
	}

	internal SPMicrofeedPost Copy()
	{
		SPMicrofeedPost sPMicrofeedPost = (SPMicrofeedPost)MemberwiseClone();
		sPMicrofeedPost.ContentDataCollection = ContentDataCollection;
		sPMicrofeedPost.LikersList = LikersList;
		if (RefRoot != null)
		{
			sPMicrofeedPost.RefRoot = RefRoot.Copy();
		}
		if (RefReply != null)
		{
			sPMicrofeedPost.RefReply = RefReply.Copy();
		}
		return sPMicrofeedPost;
	}

	private Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UserAddedToEMailSubscribedList(MicroBlogEntity user, bool RemoveFromUnsubscribed = false)
	{
		if (MicroBlogType != MicroBlogType.RootPost)
		{
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
		}
		if (!string.IsNullOrWhiteSpace(EMailUnsubscribed) && EMailUnsubscribed.Contains(user.AccountName + ';'))
		{
			if (!RemoveFromUnsubscribed)
			{
				return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
			}
			EMailUnsubscribed = EMailUnsubscribed.Replace(user.AccountName + ';', "");
		}
		if (!string.IsNullOrWhiteSpace(EMailSubscribers) && EMailSubscribers.Contains(user.AccountName + ';'))
		{
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
		}
		EMailSubscribers = user.AccountName + ';' + EMailSubscribers;
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UserAddedToEMailUnsubscribedList(MicroBlogEntity user)
	{
		if (MicroBlogType != MicroBlogType.RootPost)
		{
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
		}
		if (!string.IsNullOrWhiteSpace(EMailSubscribers) && EMailSubscribers.Contains(user.AccountName + ';'))
		{
			EMailSubscribers = EMailSubscribers.Replace(user.AccountName + ';', "");
		}
		if (!string.IsNullOrWhiteSpace(EMailUnsubscribed) && EMailUnsubscribed.Contains(user.AccountName + ';'))
		{
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
		}
		EMailUnsubscribed = user.AccountName + ';' + EMailUnsubscribed;
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UserAddedToPeopleList(string accountName, MicroBlogEntity threadOwner = null)
	{
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		checked
		{
			if (CanLike || Definition.EnablePeopleList)
			{
				bool flag = MicroBlogEntity.HasPersistedPubfeed(threadOwner);
				MaxPeopleListSize = MicroBlogEntity.MaxParticipantListSize(threadOwner);
				if (flag || ParticipantList.Count < MaxPeopleListSize)
				{
					SPOriginalIssuerType isClaimsId = SPOriginalIssuerType.Unknown;
					string text = Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary.ValidateAccountName(accountName, CurrentUser, out isClaimsId);
					PeopleCount += ParticipantList.InsertFront((isClaimsId != SPOriginalIssuerType.Unknown && isClaimsId != SPOriginalIssuerType.Windows) ? accountName : text);
					PeopleList = ParticipantList.ToString(MaxPeopleListSize);
					if (CurrentUser.DecodedClaimsNameIs(text))
					{
						ILikeIt = true;
						if (flag)
						{
							CurrentUser.SetLikedPost(ID, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like);
						}
					}
					ULS.SendTraceTag(2364432u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedPost.UserAddedToPeopleList() PeopleCount  {0} {1} {2} {3}", PeopleCount, text, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like, ID);
				}
			}
			return result;
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UserDeletedFromPeopleList(string accountName, MicroBlogEntity threadOwner = null)
	{
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		checked
		{
			if (CanLike || Definition.EnablePeopleList)
			{
				bool flag = MicroBlogEntity.HasPersistedPubfeed(threadOwner);
				MaxPeopleListSize = MicroBlogEntity.MaxParticipantListSize(threadOwner);
				SPOriginalIssuerType isClaimsId = SPOriginalIssuerType.Unknown;
				string text = Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary.ValidateAccountName(accountName, CurrentUser, out isClaimsId);
				PeopleCount -= ParticipantList.Remove((isClaimsId != SPOriginalIssuerType.Unknown && isClaimsId != SPOriginalIssuerType.Windows) ? accountName : text);
				PeopleList = ParticipantList.ToString(MaxPeopleListSize);
				if (CurrentUser.DecodedClaimsNameIs(text))
				{
					ILikeIt = false;
					if (flag)
					{
						CurrentUser.SetLikedPost(ID, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike);
					}
				}
				ULS.SendTraceTag(2364433u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedPost.UserDeletedFromPeopleList() PeopleCount {0} {1} {2} {3}", PeopleCount, text, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike, ID);
			}
			return result;
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList GetLikers(int nMax = 0)
	{
		if (Definition.CanLike && Definition.PersistToPublishedFeed && MicroBlogEntity.HasPersistedPubfeed(RootPostOwner) && PeopleCount > ParticipantList.Count)
		{
			return RootPostOwner.GetPublishedFeed().GetLikers(PostID, nMax);
		}
		return ParticipantList;
	}

	internal SPMicrofeedStatusCode Commit(bool bRetainModifiedTime = false)
	{
		ULS.SendTraceTag(6588624u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin SPMicrofeedStatusCode Commit()");
		SPMicrofeedStatusCode sPMicrofeedStatusCode = SPMicrofeedStatusCode.Success;
		if (Definition.PersistToPublishedFeed && MicroBlogEntity.HasPersistedPubfeed(RootPostOwner))
		{
			sPMicrofeedStatusCode = UpdatePublishedFeed(bRetainModifiedTime);
		}
		if (sPMicrofeedStatusCode == SPMicrofeedStatusCode.Success && Definition.PersistToCache && MicroBlogType != MicroBlogType.ReplyPost)
		{
			SPServiceContext serviceContext = Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext;
			if (!MicroBlogEntity.IsRemoteUPA(serviceContext, RootPostOwner))
			{
				if (!bRetainModifiedTime && !Definition.PersistToPublishedFeed)
				{
					Modified = DateTime.UtcNow;
				}
				sPMicrofeedStatusCode = ((!(Definition.DefinitionName == "Microsoft.SharePoint.Microfeed.ColleagueFollowing")) ? RootPostOwner.GetConsolidatedFeed().PublishPost(this) : PersistColleagueFollowingPostToCache());
			}
			else
			{
				ULS.SendTraceTag(2472073u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedPost.Commit: Dropping remote cache update for {0}", RootPostOwner.Identifier);
			}
		}
		ULS.SendTraceTag(6588625u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End SPMicrofeedStatusCode Commit()");
		return sPMicrofeedStatusCode;
	}

	private SPMicrofeedStatusCode PersistColleagueFollowingPostToCache()
	{
		SPMicrofeedPost sPMicrofeedPost = null;
		SPMicrofeedStatusCode sPMicrofeedStatusCode = SPMicrofeedStatusCode.Success;
		m_retOptions = new SPMicrofeedRetrievalOptions();
		m_retOptions.IncludedTypes = MicroBlogType.MyRootPosts;
		m_retOptions.CurrentUser = CurrentUser;
		if ((sPMicrofeedPost = FetchExistingColleagueFollowingPostFromCache()) == null)
		{
			Guid uniqueID = UniqueID;
			UniqueID = Guid.Parse("92BFF0DF6DF748EF8AD9D93788CB7C6E");
			RootPostUniqueID = UniqueID;
			sPMicrofeedStatusCode = RootPostOwner.GetConsolidatedFeed().PublishPost(this);
			UniqueID = uniqueID;
			RootPostUniqueID = UniqueID;
			if (sPMicrofeedStatusCode == SPMicrofeedStatusCode.Success)
			{
				ULS.SendTraceTag(1893336u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogPost.PersistColleagueFollowingPostToCache: Creating new colleague following post for {0} with {1} as followed colleague.", RootPostOwner.AccountName, m_postOptions.PeopleList[0]);
			}
		}
		else if (m_postOptions != null && m_postOptions.PeopleList.Count == 1 && sPMicrofeedPost.UserAddedToPeopleList(m_postOptions.PeopleList[0]) == Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue)
		{
			sPMicrofeedStatusCode = RootPostOwner.GetConsolidatedFeed().PublishPost(sPMicrofeedPost);
			if (sPMicrofeedStatusCode == SPMicrofeedStatusCode.Success)
			{
				ULS.SendTraceTag(1893337u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogPost.PersistColleagueFollowingPostToCache: Adding {0} to {1}'s colleague following post.", m_postOptions.PeopleList[0], RootPostOwner.AccountName);
			}
		}
		return sPMicrofeedStatusCode;
	}

	private SPMicrofeedPost FetchExistingColleagueFollowingPostFromCache()
	{
		SPMicrofeedPost sPMicrofeedPost = null;
		try
		{
			return RootPostOwner.GetConsolidatedFeed().GetMicrofeedPost(m_retOptions, "92BFF0DF6DF748EF8AD9D93788CB7C6E");
		}
		catch
		{
			ULS.SendTraceTag(1893338u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogPost.FetchExistingColleagueFollowingPostFromCache: Colleague following post not found for {0}", RootPostOwner.AccountName);
			return null;
		}
	}

	internal MicroBlogEntity GetUserFromPeopleList(int userIndex)
	{
		MicroBlogEntity result = null;
		if (ParticipantList.Count > 0 && userIndex < ParticipantList.Count)
		{
			string mbeIdentifier = ParticipantList[userIndex];
			result = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(mbeIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
		}
		return result;
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntry FeedCacheEntry()
	{
		bool flag = (MicroBlogType & MicroBlogType.RefPosts) != 0;
		SPMicrofeedPost sPMicrofeedPost = ((!flag) ? null : ((RefReply != null) ? RefReply : RefRoot));
		Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = ((!flag || RefRoot == null || RefRoot.Author == null) ? null : RefRoot.Author.FeedCacheEntity());
		if (sPMicrofeedPost != null && UniqueID == Guid.Empty)
		{
			UniqueID = sPMicrofeedPost.UniqueID;
		}
		Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = FeedCacheEntry(new Microsoft.Office.Server.Microfeed.MicrofeedData(this), feedCacheEntity);
		if (!RootPostOwner.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && !RootPostOwner.IsCompanyFeedTag())
		{
			feedCacheEntry.AuthorDetails = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData>.ToDcsString(new Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData(Author));
		}
		if (RefRoot != null)
		{
			if (flag)
			{
				if (feedCacheEntity != null)
				{
					feedCacheEntry.RefEntityId = feedCacheEntity.CacheIdentifier;
				}
				feedCacheEntry.RefEntryId = RefRoot.RootPostUniqueID.ToString("N");
				return feedCacheEntry;
			}
			RefRoot.AddPostParticipantsToCacheEntry(feedCacheEntry);
			feedCacheEntry.EntrySecondaryData1 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(RefRoot));
		}
		if (RefReply != null)
		{
			RefReply.AddPostParticipantsToCacheEntry(feedCacheEntry);
			feedCacheEntry.EntrySecondaryData2 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(RefReply));
		}
		return feedCacheEntry;
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntry FeedCacheEntry(Microsoft.Office.Server.Microfeed.MicrofeedData postData, Microsoft.Office.Server.FeedCache.FeedCacheEntity refEntity, MicroBlogEntity author = null)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = new Microsoft.Office.Server.FeedCache.FeedCacheEntry(postData.UniqueID.ToString("N"));
		feedCacheEntry.EntryData = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(postData);
		feedCacheEntry.MicroBlogType = postData.MicroBlogType;
		feedCacheEntry.MicroBlogDefinitionId = postData.DefinitionID;
		feedCacheEntry.EntryModifiedUtcTime = postData.Modified.ToUniversalTime();
		if (author != null)
		{
			feedCacheEntry.AuthorDetails = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData>.ToDcsString(new Microsoft.Office.Server.Microfeed.SPMicrofeedEntityData(author));
		}
		postData.AddPostParticipantsToCacheEntry(feedCacheEntry);
		Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData = postData.EntrySecondaryData1 as Microsoft.Office.Server.Microfeed.MicrofeedData;
		if (microfeedData != null)
		{
			feedCacheEntry.EntrySecondaryData1 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(microfeedData);
			if ((postData.MicroBlogType & 0x1B8) != 0)
			{
				feedCacheEntry.RefEntityId = ((refEntity != null) ? refEntity.CacheIdentifier : microfeedData.RootPostOwnerID);
				feedCacheEntry.RefEntryId = microfeedData.RootPostUniqueID.ToString("N");
			}
			microfeedData.AddPostParticipantsToCacheEntry(feedCacheEntry);
		}
		Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData2 = postData.EntrySecondaryData2 as Microsoft.Office.Server.Microfeed.MicrofeedData;
		if (microfeedData2 != null)
		{
			feedCacheEntry.EntrySecondaryData2 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(microfeedData2);
			microfeedData2.AddPostParticipantsToCacheEntry(feedCacheEntry);
		}
		return feedCacheEntry;
	}

	internal void AddPostParticipantsToCacheEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntry cacheEntry)
	{
		if ((MicroBlogType & MicroBlogType.NonRefPosts) != MicroBlogType.None)
		{
			cacheEntry.AddParticipants(AuthorID);
			cacheEntry.AddParticipants(RootPostOwnerID);
			cacheEntry.AddParticipants(ParticipantList);
			if (ContentDataCollection.ContentDataCollection.Count > 0)
			{
				cacheEntry.AddParticipants(ContentDataCollection.AccountNames());
			}
		}
		checked
		{
			cacheEntry.SecurityTrim += ContentDataCollection.TrimmableContentData().Count;
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus LockPost(bool systemLock = false)
	{
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		if (systemLock || CanLock)
		{
			Attributes = Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes.Locked;
			InitializeAttributes();
		}
		return result;
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UnLockPost(bool systemUnLock = false)
	{
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		if (systemUnLock || (Locked && CanLock))
		{
			Attributes = Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes.None;
			InitializeAttributes();
		}
		return result;
	}

	internal void IncrementReplyCount()
	{
		checked
		{
			if (CanReply)
			{
				ReplyCount++;
				InitializeAttributes();
			}
		}
	}

	internal void DecrementReplyCount()
	{
		checked
		{
			ReplyCount--;
			InitializeAttributes();
		}
	}

	private void InitializeAttributes()
	{
		Locked = Attributes == Microsoft.Office.Server.Microfeed.MicroBlogItemAttributes.Locked;
		bool isOwner = CurrentUser == RootPostOwner;
		bool isAuthor = CurrentUser == Author;
		SetCanDeleteAttribute(isOwner, isAuthor);
		SetCanLockAttribute(isOwner, isAuthor);
		SetCanLikeAttribute();
		SetCanReplyAttribute();
		SetCanHaveAttachmentAttribute();
		SetCanFollowUpAttribute();
		if (!NewPost && m_retOptions != null && !m_retOptions.ContentOnly)
		{
			SetILikeItAttribute();
		}
		SetIgnorePostAttribute(isOwner, isAuthor);
	}

	private void SetCanDeleteAttribute(bool isOwner, bool isAuthor)
	{
		CanDelete = Definition.CanDelete;
		if (!CanDelete)
		{
			return;
		}
		CanDeleteBecauseAdmin = false;
		if (!isOwner && !isAuthor)
		{
			if (CurrentUser.IsAdmin)
			{
				CanDeleteBecauseAdmin = true;
			}
			else
			{
				CanDelete = false;
			}
		}
	}

	private void SetCanLockAttribute(bool isOwner, bool isAuthor)
	{
		CanLock = Definition.CanLock;
		if (CanLock)
		{
			if (!isOwner && !isAuthor && !CurrentUser.IsAdmin)
			{
				CanLock = false;
			}
			if (MicroBlogType != MicroBlogType.RootPost)
			{
				CanLock = false;
			}
		}
	}

	private void SetCanReplyAttribute()
	{
		CanReply = Definition.CanReply;
		if (CanReply)
		{
			if (Locked)
			{
				CanReply = false;
			}
			if (MicroBlogType != MicroBlogType.RootPost)
			{
				CanReply = false;
			}
			if (ReplyCount >= 100)
			{
				CanReply = false;
			}
		}
	}

	private void SetCanLikeAttribute()
	{
		CanLike = Definition.CanLike;
		if (CanLike)
		{
			if (Locked)
			{
				CanLike = false;
			}
			if (MicroBlogType != MicroBlogType.RootPost && MicroBlogType != MicroBlogType.ReplyPost)
			{
				CanLike = false;
			}
		}
	}

	private void SetCanFollowUpAttribute()
	{
		CanFollowUp = Definition.CanFollowUp;
		if (CanFollowUp)
		{
			if (MicroBlogType != MicroBlogType.RootPost && MicroBlogType != MicroBlogType.ReplyPost)
			{
				CanFollowUp = false;
			}
			if (!CurrentUser.UserCapabilities.HasFlag(PersonalSiteCapabilities.MyTasksDashboard))
			{
				CanFollowUp = false;
			}
		}
	}

	private void SetILikeItAttribute()
	{
		ILikeIt = false;
		if (Definition.CanLike)
		{
			ILikeIt = ParticipantList.Contains(CurrentUser.AccountName);
			if (!ILikeIt && Definition.PersistToPublishedFeed && (RootPostOwner == null || !RootPostOwner.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No)) && MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
			{
				ILikeIt = CurrentUser.IsLikedPost(ID);
			}
		}
	}

	private void SetIgnorePostAttribute(bool isOwner, bool isAuthor)
	{
		if (Definition.IsPrivate && !isOwner)
		{
			IgnorePost = true;
		}
		if (!Definition.IsEnabled)
		{
			IgnorePost = true;
		}
	}

	internal bool IgnoreMicrofeedPost(SPMicrofeedRetrievalOptions retOptions)
	{
		if (IgnorePost)
		{
			return true;
		}
		if (Definition != null && !Definition.IsEnabled)
		{
			return true;
		}
		if ((retOptions.IncludedTypes & MicroBlogType) == 0)
		{
			return true;
		}
		if (retOptions.DropAllSecurityTrimmablePosts)
		{
			List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list = ContentDataCollection.TrimmableContentData();
			if (list != null && list.Count > 0)
			{
				return true;
			}
		}
		if (retOptions.DropAllSecurityTrimmablePosts && MicroBlogType == MicroBlogType.RootPost && retOptions.ThreadOwner.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return true;
		}
		if (MicroBlogType == MicroBlogType.RefMention && (CurrentUser != RootPostOwner || retOptions.IsPublicView))
		{
			return true;
		}
		if (Definition.IsPrivate && CurrentUser != RootPostOwner)
		{
			return true;
		}
		if (retOptions.PostDefinitionFilter != null && retOptions.PostDefinitionFilter.Count > 0 && !retOptions.PostDefinitionFilter.Contains(Definition.DefinitionName))
		{
			return true;
		}
		return false;
	}

	private void SetCanHaveAttachmentAttribute()
	{
		CanHaveAttachments = Definition.CanHaveAttachments;
		if (CanHaveAttachments)
		{
			if (Locked)
			{
				CanHaveAttachments = false;
			}
			if (MicroBlogType != MicroBlogType.RootPost && MicroBlogType != MicroBlogType.ReplyPost)
			{
				CanHaveAttachments = false;
			}
		}
	}

	private SPMicrofeedStatusCode UpdatePublishedFeed(bool bRetainModifiedTime = false)
	{
		ULS.SendTraceTag(6588626u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin UpdatePublishedFeed()");
		using (new SPMonitoredScope(" Microfeed - Creating Post : MfP.UpdatePublishedFeed"))
		{
			try
			{
				CommonPublishedMicroFeedListItemUpdate(bRetainModifiedTime);
				if (NewPost)
				{
					NewPost = false;
				}
				ULS.SendTraceTag(6588627u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End UpdatePublishedFeed()");
				return SPMicrofeedStatusCode.Success;
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1585728u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.UpdatePublishedFeed Exception:[{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogPost_Error_SavingToPublishedFeed, ex2);
			}
		}
	}

	private void CommonPublishedMicroFeedListItemUpdate(bool bRetainModifiedTime)
	{
		try
		{
			using (new MBUtilities.SPSecCatchAccessDeniedException())
			{
				int num = 0;
				Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus sPMicroFeedUpdateStatus = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
				using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
				Microsoft.Office.Server.Microfeed.SPMicrofeedStore store = sPMicrofeedStoreContextWrapper.Store;
				if (store == null)
				{
					return;
				}
				do
				{
					Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData = null;
					try
					{
						num = checked(num + 1);
						if (NewPost)
						{
							Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(RootPostOwner);
							sPMicrofeedData = store.NewItem(storeIdentifier);
						}
						else
						{
							Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier2 = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(RootPostOwner, UniqueID, PostID);
							sPMicrofeedData = store.GetItem(storeIdentifier2, forUpdate: true);
						}
						if (sPMicrofeedData == null)
						{
							continue;
						}
						sPMicrofeedData.ItemType = MicroBlogType;
						if (UpdateOperationType != Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.None)
						{
							if (m_retOptions != null)
							{
								UpdateFromMicroFeedData(m_retOptions, new Microsoft.Office.Server.Microfeed.MicrofeedData(sPMicrofeedData));
							}
							sPMicroFeedUpdateStatus = ExecuteMicroFeedUpdateOperation();
						}
						if (sPMicroFeedUpdateStatus == Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue)
						{
							SPWeb sPWeb = null;
							if (NewPost && MediaLink != null && MediaLink.Href != null && Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(MediaLink.Href))
							{
								Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier sPMicrofeedStoreIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(sPMicrofeedData.TargetIdentifier);
								sPWeb = store.WebCache.GetWeb(sPMicrofeedStoreIdentifier.SiteId, sPMicrofeedStoreIdentifier.WebId, elevated: false);
								if (Author.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && sPWeb.WebTemplateId != 1)
								{
									try
									{
										sPWeb = store.WebCache.GetWeb(Author.SiteID, Author.WebID, elevated: false);
									}
									catch (Exception ex)
									{
										ULS.SendTraceTag(2766980u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate: Could not access author's site. Exception: {0}", ex.ToString());
										sPWeb = null;
									}
								}
							}
							UpdatePublishedFeedMBListItem(sPMicrofeedData, sPWeb, bRetainModifiedTime, UpdateOperationType);
						}
						sPMicroFeedUpdateStatus = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Success;
						UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.None;
					}
					catch (MicrofeedException)
					{
						throw;
					}
					catch (UnauthorizedAccessException ex3)
					{
						ULS.SendTraceTag(1618119u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate, UnauthorizedAccessException:[{0}]", ex3.ToString());
						throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex3);
					}
					catch (SPException ex4)
					{
						if (ex4.ErrorCode == -2130575282)
						{
							ULS.SendTraceTag(6123851u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate, Save Exception:[{0}]", ex4.ToString());
							throw new MicrofeedException(SPMicrofeedStatusCode.WarningSiteStorageQuotaExceeded, ex4);
						}
						sPMicroFeedUpdateStatus = HandlerCommonPublishedMicrofeedListItemUpdateException(ex4, sPMicrofeedData, num);
					}
					catch (Exception ex5)
					{
						sPMicroFeedUpdateStatus = HandlerCommonPublishedMicrofeedListItemUpdateException(ex5, sPMicrofeedData, num);
					}
					finally
					{
						if (sPMicroFeedUpdateStatus != Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Success && sPMicrofeedData != null && sPMicrofeedData.AttachedExternalItem != null)
						{
							sPMicrofeedData.AttachedExternalItem.Delete();
						}
					}
				}
				while (sPMicroFeedUpdateStatus != Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Success);
			}
		}
		catch (MicrofeedException)
		{
			throw;
		}
		catch (Exception ex7)
		{
			ULS.SendTraceTag(1585731u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate Exception:[{0}]", ex7.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogPost_Error_SavingToPublishedFeed, ex7);
		}
	}

	private Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus HandlerCommonPublishedMicrofeedListItemUpdateException(Exception ex, Microsoft.Office.Server.Microfeed.SPMicrofeedData item, int updateAttemptCount)
	{
		if (updateAttemptCount >= Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts)
		{
			ULS.SendTraceTag(2364434u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate, Save Conflict Exception:[{0}], StoreIdentifier:[{1}]", ex.ToString(), (item != null && item.StoreIdentifier != null) ? item.StoreIdentifier.ToString() : "");
			throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_Updating_Item, ex);
		}
		ULS.SendTraceTag(1618120u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogPost.CommonPublishedMicroFeedListItemUpdate, Retry Attempt :{0} / {1}, Exception:[{2}] ", updateAttemptCount, Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts, ex.ToString());
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
	}

	private Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus ExecuteMicroFeedUpdateOperation()
	{
		Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		switch (UpdateOperationType)
		{
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Post:
			result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.PostReply:
			result = Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UpdateDigest:
			result = UpdateRootPostWithNewReply();
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.DeleteById:
			result = UpdateRootPostOnReplyDeletion();
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnsubscribeFromEmail:
			result = UserAddedToEMailUnsubscribedList(CurrentUser);
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like:
			result = UserAddedToPeopleList(PeopleListUserName, RootPostOwner);
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike:
			result = UserDeletedFromPeopleList(PeopleListUserName, RootPostOwner);
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Lock:
			result = LockPost();
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLock:
			result = UnLockPost();
			break;
		case Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.ReferencePosts:
			result = RefPostsAreUpdated(RefPost);
			break;
		}
		return result;
	}

	private Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UpdateRootPostOnReplyDeletion()
	{
		if (MicroBlogType.HasFlag(MicroBlogType.RootPost))
		{
			DecrementReplyCount();
			if ((RefReply != null && RefReply == PostToDelete) || (RefRoot != null && RefRoot == PostToDelete))
			{
				RefRoot = null;
				RefReply = null;
				List<SPMicrofeedPost> list = SPMicrofeedThread.FetchRootPostReplies(Microsoft.Office.Server.Microfeed.MicroBlogLimits.MinRepliesPerThread, PostID, m_retOptions, RootPostOwner);
				if (list.Count > 0)
				{
					RefRoot = list[0];
				}
				if (list.Count > 1)
				{
					RefReply = list[1];
				}
			}
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		}
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
	}

	private Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus UpdateRootPostWithNewReply()
	{
		if (MicroBlogType.HasFlag(MicroBlogType.RootPost))
		{
			IncrementReplyCount();
			if (CurrentUser.EmailNotificationsEnabled)
			{
				UserAddedToEMailSubscribedList(CurrentUser);
			}
			RefReply = RefRoot;
			RefRoot = NewReply;
			return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
		}
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.NoOp;
	}

	internal Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus RefPostsAreUpdated(SPMicrofeedPost mbRefPost)
	{
		if ((MicroBlogType & MicroBlogType.RootPost) != MicroBlogType.None)
		{
			if (RefReply != null && RefReply.ID == mbRefPost.ID)
			{
				RefReply = mbRefPost;
				return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
			}
			if (RefRoot != null && RefRoot.ID == mbRefPost.ID)
			{
				RefRoot = mbRefPost;
				return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
			}
		}
		return Microsoft.Office.Server.Microfeed.SPMicroFeedUpdateStatus.Continue;
	}

	internal void UpdatePublishedFeedMBListItem(Microsoft.Office.Server.Microfeed.SPMicrofeedData postData, SPWeb attachmentWeb, bool bRetainModifiedTime, Microsoft.Office.Server.Microfeed.SPMicroFeedOperations operation)
	{
		using (new SPMonitoredScope("SPMicrofeedPost.UpdatePublishedFeedMBListItem"))
		{
			bool flag = false;
			if (NewPost)
			{
				postData.DefinitionId = DefinitionId;
				if (RootPostOwner.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && ContentDataCollection.TrimmableContentData().Count > 0)
				{
					postData.PromoteDefinitionToPrivateFolder = true;
				}
				postData["MicroBlogType"] = (int)MicroBlogType;
				postData["DefinitionId"] = DefinitionId;
				postData["RootPostID"] = RootPostID;
				postData["RootPostOwnerID"] = ((RootPostOwner.EntityType == MicroBlogEntityType.User) ? RootPostOwner.AccountName : RootPostOwner.Identifier);
				postData["Content"] = Content;
				postData["ContentData"] = ((ContentDataCollection.ContentDataCollection.Count == 0) ? string.Empty : Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection>.ToDcsString(ContentDataCollection));
				postData["PostSource"] = PostSource;
				postData["PostSourceUri"] = PostSourceUri;
				postData["Attributes"] = (int)Attributes;
				postData["PostAuthor"] = CurrentUser.AccountName;
				postData["RootPostUniqueID"] = RootPostUniqueID.ToString("N");
				if (MediaLink != null)
				{
					string description = MediaLink.Name;
					if (string.IsNullOrWhiteSpace(MediaLink.Name))
					{
						description = "0384F497-14C2-4F3F-A097-8BFB4EEDC627";
					}
					else if (MediaLink.Href != null && Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(MediaLink.Href))
					{
						if (MediaLink.LinkType == SPMicrofeedLinkType.Image)
						{
							ProcessImageAttachment(attachmentWeb, postData);
							flag = true;
						}
						else if (MediaLink.LinkType == SPMicrofeedLinkType.Document)
						{
							ProcessFileAttachment(attachmentWeb, postData);
						}
					}
					bool flag2 = false;
					if ((MediaLink.Href != null && MediaLink.Href.PathAndQuery != null && MediaLink.Href.PathAndQuery.Length > 255) || (MediaLink.ClickAction != null && MediaLink.ClickAction.ActionUri != null && MediaLink.ClickAction.ActionUri.PathAndQuery != null && MediaLink.ClickAction.ActionUri.PathAndQuery.Length > 255) || (MediaLink.ContentUri != null && MediaLink.ContentUri.PathAndQuery != null && MediaLink.ContentUri.PathAndQuery.Length > 255))
					{
						flag2 = true;
					}
					if (!flag2)
					{
						postData["MediaLinkType"] = (int)MediaLink.LinkType;
						postData["MediaLinkURI"] = ConvertToSPFieldUrlValue(description, MediaLink.Href);
						postData["MediaLinkDescription"] = MediaLink.Description;
						postData["MediaLinkUISnippet"] = ConvertToSPFieldUrlValue(description, MediaLink.PreviewPictureUrl);
						postData["MediaLinkContentURI"] = ConvertToSPFieldUrlValue(description, MediaLink.ContentUri);
						postData["MediaLength"] = MediaLink.Length;
						postData["MediaWidth"] = MediaLink.Width;
						postData["MediaHeight"] = MediaLink.Height;
						postData["MediaPreviewWidth"] = MediaLink.PreviewWidth;
						postData["MediaPreviewHeight"] = MediaLink.PreviewHeight;
						if (MediaLink.ClickAction != null)
						{
							postData["MediaActionClickKind"] = (int)MediaLink.ClickAction.Kind;
							postData["MediaActionClickUrl"] = ConvertToSPFieldUrlValue(null, MediaLink.ClickAction.ActionUri);
							postData["MediaActionWidth"] = MediaLink.ClickAction.Width;
							postData["MediaActionHeight"] = MediaLink.ClickAction.Height;
						}
					}
				}
				if (SearchAttributesInitialized())
				{
					List<SPMicrofeedDataLink> list = ContentDataCollection.TagDataLinks();
					StringBuilder stringBuilder = new StringBuilder();
					foreach (SPMicrofeedDataLink item in list)
					{
						if (item.DataLinkType == SPMicrofeedDataLinkTypes.Tag)
						{
							if (stringBuilder.Length > 0)
							{
								stringBuilder.Append(';');
							}
							stringBuilder.Append(item.Name);
							stringBuilder.Append('|');
							stringBuilder.Append(item.UniqueId);
						}
					}
					postData["HashTags"] = stringBuilder.ToString();
					postData["Title"] = SearchTitle;
					postData["SearchContent"] = SearchContent;
				}
			}
			postData["PeopleList"] = PeopleList;
			postData["PeopleCount"] = PeopleCount;
			if (operation == Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like || operation == Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike)
			{
				postData.SetLiker(PeopleListUserName, (Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation)operation, PeopleCount, MaxPeopleListSize);
			}
			postData["ReplyCount"] = ReplyCount;
			postData["eMailSubscribers"] = EMailSubscribers;
			postData["eMailUnsubscribed"] = EMailUnsubscribed;
			postData["Attributes"] = (int)Attributes;
			if (RefRoot != null)
			{
				postData["RefRoot"] = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(RefRoot));
			}
			else
			{
				postData["RefRoot"] = string.Empty;
			}
			if (RefReply != null)
			{
				postData["RefReply"] = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(RefReply));
			}
			else
			{
				postData["RefReply"] = string.Empty;
			}
			if (!string.IsNullOrWhiteSpace(ReferenceID))
			{
				postData["ReferenceID"] = ReferenceID;
			}
			else
			{
				postData["ReferenceID"] = string.Empty;
			}
			if (!string.IsNullOrEmpty(RemoteLocation))
			{
				postData["RemoteLocation"] = RemoteLocation;
			}
			if (NewPost)
			{
				postData.Update();
				if (MicroBlogType != MicroBlogType.RefMention)
				{
					if (flag)
					{
						MediaLink.Href = new Uri(MediaLink.Href.OriginalString.Replace("http://tempfeedattachmentpath/", postData.UrlPrefix));
						MediaLink.PreviewPictureUrl = MediaLink.Href;
					}
					Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = postData.StoreIdentifier;
					PostID = storeIdentifier.PostId;
					UniqueID = storeIdentifier.UniqueId;
					if ((MicroBlogType & MicroBlogType.MyRootPosts) != MicroBlogType.None)
					{
						RootPostID = PostID;
						RootPostUniqueID = UniqueID;
					}
					ID = MBUtilities.ToPostIdentifier(RootPostOwner, UniqueID, RootPostID, PostID);
				}
				return;
			}
			if (bRetainModifiedTime)
			{
				postData.SystemUpdate();
			}
			else
			{
				postData.Update();
				Modified = DateTime.UtcNow;
			}
			if (operation == Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like || operation == Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike)
			{
				int num = (int)postData["PeopleCount"];
				string text = (string)postData["PeopleList"];
				if (PeopleCount != num)
				{
					ULS.SendTraceTag(2430080u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedPost.UpdatePublishedFeedMBListItem() PeopleCount on {0} fixup from {1} to {2} {3}", Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like, PeopleCount, num, ID);
					PeopleCount = num;
				}
				if (PeopleList != text)
				{
					ULS.SendTraceTag(2430081u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedPost.UpdatePublishedFeedMBListItem() PeopleList on {0} fixup from {1} to {2} {3}", Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like, PeopleList, text, ID);
					PeopleList = text;
					participantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(PeopleList);
				}
			}
		}
	}

	internal static byte[] GetTemporaryAttachmentBytes(Uri url)
	{
		string text = null;
		byte[] array = null;
		try
		{
			text = url.ToString();
			array = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetData(text);
			if (array == null)
			{
				ULS.SendTraceTag(2369094u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Fetching attachment from disk: {0}", url);
				Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore();
				using BinaryReader binaryReader = new BinaryReader(sPMicrofeedAttachmentStore.GetImage(text = url.AbsoluteUri));
				array = binaryReader.ReadBytes(checked((int)binaryReader.BaseStream.Length));
			}
			return array;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1344648u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedPost GetTemporaryImageBytes: Temporary image path: {0}, Exception ({1})", text, ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture);
		}
	}

	private void ProcessImageAttachment(SPWeb web, Microsoft.Office.Server.Microfeed.SPMicrofeedData postData)
	{
		checked
		{
			try
			{
				string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(UrlUtility.ConvertToLegalFileName(MediaLink.Name, '_'));
				ImageFormat jpeg = ImageFormat.Jpeg;
				byte[] temporaryAttachmentBytes = GetTemporaryAttachmentBytes(MediaLink.Href);
				Size size = Size.Empty;
				Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo sPMicrofeedThumbnailInfo = null;
				string text = null;
				Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailInfo sPMicrofeedThumbnailInfo2 = null;
				string text2 = null;
				bool flag = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsThumbnailUri(MediaLink.Href);
				if (flag)
				{
					text = Path.ChangeExtension(fileNameWithoutExtension, "jpg");
					postData.AddAttachment(text, temporaryAttachmentBytes);
				}
				else
				{
					sPMicrofeedThumbnailInfo = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.CreateThumbnail(temporaryAttachmentBytes, 1, 300, jpeg);
					using (sPMicrofeedThumbnailInfo.OriginalImage)
					{
						size = sPMicrofeedThumbnailInfo.OriginalImage.Size;
						string extensionForImageFormat = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetExtensionForImageFormat(sPMicrofeedThumbnailInfo.OriginalImage.RawFormat);
						if (MediaLink.ContentUri == null)
						{
							if (web == null)
							{
								throw new InvalidOperationException("Cannot save original image; the target site is unavailable.");
							}
							postData.AttachedExternalItem = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.SaveAttachment(web, temporaryAttachmentBytes, fileNameWithoutExtension, extensionForImageFormat, isImage: true);
						}
						if (sPMicrofeedThumbnailInfo.Status == Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.SameAsOriginalImage)
						{
							text = Path.ChangeExtension(fileNameWithoutExtension, extensionForImageFormat);
							postData.AddAttachment(text, temporaryAttachmentBytes);
							text2 = text;
							sPMicrofeedThumbnailInfo2 = sPMicrofeedThumbnailInfo;
						}
						else
						{
							if (sPMicrofeedThumbnailInfo.Status != Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.Created)
							{
								ULS.SendTraceTag(2959139u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedPost.ConvertTemporaryImageToAttachmentImage: Could not create thumbnail. Original image size: ({0})", size);
								throw new InvalidOperationException("The attached image is invalid.");
							}
							string extensionForImageFormat2 = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.GetExtensionForImageFormat(jpeg);
							text = Path.ChangeExtension(fileNameWithoutExtension, extensionForImageFormat2);
							postData.AddAttachment(text, sPMicrofeedThumbnailInfo.ThumbnailBytes);
							sPMicrofeedThumbnailInfo2 = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.CreateThumbnail(sPMicrofeedThumbnailInfo.OriginalImage, 301, 1024, jpeg);
							if (sPMicrofeedThumbnailInfo2.Status == Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.Created)
							{
								text2 = "Large_" + Path.ChangeExtension(fileNameWithoutExtension, extensionForImageFormat2);
								postData.AddAttachment(text2, sPMicrofeedThumbnailInfo2.ThumbnailBytes);
							}
							else if (sPMicrofeedThumbnailInfo2.Status == Microsoft.Office.Server.Microfeed.SPMicrofeedThumbnailStatus.SameAsOriginalImage)
							{
								text2 = "Large_" + Path.ChangeExtension(fileNameWithoutExtension, extensionForImageFormat);
								postData.AddAttachment(text2, temporaryAttachmentBytes);
							}
							else
							{
								text2 = text;
								sPMicrofeedThumbnailInfo2 = sPMicrofeedThumbnailInfo;
							}
						}
					}
				}
				postData.SystemUpdate();
				MediaLink.Href = new Uri(MBUtilities.SerializeUrlForStorage(postData.UrlPrefix + text));
				if (!flag)
				{
					MediaLink.Width = (uint)size.Width;
					MediaLink.Height = (uint)size.Height;
					MediaLink.PreviewWidth = (uint)sPMicrofeedThumbnailInfo.ThumbnailSize.Width;
					MediaLink.PreviewHeight = (uint)sPMicrofeedThumbnailInfo.ThumbnailSize.Height;
					if (sPMicrofeedThumbnailInfo2 != null)
					{
						MediaLink.ClickAction = new SPMicrofeedLinkAction
						{
							Kind = SPMicrofeedLinkActionKind.AdHocAction,
							ActionUri = new Uri(MBUtilities.SerializeUrlForStorage(postData.UrlPrefix + text2)),
							Width = (uint)sPMicrofeedThumbnailInfo2.ThumbnailSize.Width,
							Height = (uint)sPMicrofeedThumbnailInfo2.ThumbnailSize.Height
						};
					}
					if (postData.AttachedExternalItem != null)
					{
						string url = UrlUtility.EnsureTrailingSlash(web.Url) + postData.AttachedExternalItem.Url;
						MediaLink.ContentUri = new Uri(MBUtilities.SerializeUrlForStorage(url));
					}
				}
				MediaLink.PreviewPictureUrl = MediaLink.Href;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1958544u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedPost ConvertTemporaryImageToAttachmentImage: Exception: {0}", ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture);
			}
		}
	}

	private void ProcessFileAttachment(SPWeb web, Microsoft.Office.Server.Microfeed.SPMicrofeedData postData)
	{
		try
		{
			byte[] temporaryAttachmentBytes = GetTemporaryAttachmentBytes(MediaLink.Href);
			string text = UrlUtility.ConvertToLegalFileName(MediaLink.Name, '_');
			string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(text);
			string extension = Path.GetExtension(text);
			if (web != null)
			{
				postData.AttachedExternalItem = Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.SaveAttachment(web, temporaryAttachmentBytes, fileNameWithoutExtension, extension, isImage: false);
				if (postData.AttachedExternalItem != null)
				{
					string text2 = UrlUtility.EnsureTrailingSlash(web.Url) + postData.AttachedExternalItem.Url;
					SPSocialAttachment sPSocialAttachment = Microsoft.Office.Server.Social.SPSocialLinkPreviewManager.GeneratePreview(new Uri(text2));
					if (sPSocialAttachment != null)
					{
						sPSocialAttachment.Name = text;
						MediaLink = sPSocialAttachment.ToMicrofeedLink();
					}
					else
					{
						SPMicrofeedLink mediaLink = MediaLink;
						Uri contentUri = (MediaLink.Href = new Uri(MBUtilities.SerializeUrlForStorage(text2)));
						mediaLink.ContentUri = contentUri;
					}
					return;
				}
				throw new InvalidOperationException("Could not save attachment in public folder.");
			}
			throw new InvalidOperationException("Cannot save attachment; the target site is unavailable.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2884429u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedPost.ProcessFileAttachment: Exception: {0}", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture);
		}
	}

	private SPFieldUrlValue ConvertToSPFieldUrlValue(string description, Uri uri)
	{
		SPFieldUrlValue sPFieldUrlValue = null;
		if (uri != null)
		{
			sPFieldUrlValue = new SPFieldUrlValue(MBUtilities.UriToString(uri));
			sPFieldUrlValue.Description = description;
		}
		return sPFieldUrlValue;
	}

	public override bool Equals(object obj)
	{
		if (!(obj is SPMicrofeedPost sPMicrofeedPost))
		{
			return false;
		}
		if (base.Equals(obj))
		{
			return ID == sPMicrofeedPost.ID;
		}
		return false;
	}

	public bool Equals(SPMicrofeedPost p)
	{
		if (base.Equals(p))
		{
			return ID == p.ID;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return ID.GetHashCode();
	}

	public static bool operator ==(SPMicrofeedPost a, SPMicrofeedPost b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		return a.ID == b.ID;
	}

	public static bool operator !=(SPMicrofeedPost a, SPMicrofeedPost b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		return !(a.ID == b.ID);
	}

	private void PostFillOperations()
	{
		ID = MBUtilities.ToPostIdentifier(RootPostOwner, UniqueID, RootPostID, PostID);
		InitializeAttributes();
	}

	internal void ResolveUserEntities(SPServiceContext callerContext)
	{
		if (MicroBlogEntity.IsNullOrPlaceholder(RootPostOwner))
		{
			RootPostOwner = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(RootPostOwnerID, Microsoft.Office.Server.Microfeed.Lookup.Deferred, callerContext);
		}
		if (MicroBlogEntity.IsNullOrPlaceholder(Author))
		{
			Author = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(AuthorID, Microsoft.Office.Server.Microfeed.Lookup.Deferred, callerContext);
		}
		foreach (string item in ContentDataCollection.AccountNames())
		{
			CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(item, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
		}
		if (!Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.IsValid(ID))
		{
			ID = MBUtilities.ToPostIdentifier(RootPostOwner, UniqueID, RootPostID, PostID);
			ULS.SendTraceTag(1577175u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedPost.ResolveUserEntities post [{0}] lookup correction of thread id to {1}", RootPostOwner.AccountName, ID);
		}
		if (RefRoot != null)
		{
			RefRoot.ResolveUserEntities(callerContext);
		}
		if (RefReply != null)
		{
			RefReply.ResolveUserEntities(callerContext);
		}
	}

	private bool SearchAttributesInitialized()
	{
		try
		{
			SearchContent = string.Empty;
			SearchTitle = string.Empty;
			if (Definition.PersistToPublishedFeed && !Definition.PersistToPrivateFolder)
			{
				Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser sPMFPDTemplateParser = new Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser(this);
				SearchTitle = sPMFPDTemplateParser.SearchTitle();
				SearchContent = sPMFPDTemplateParser.SearchContent();
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1339906u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicrofeedPost.InitializeSearchAttributes. Exception: {0}", ex.ToString());
		}
		return false;
	}

	internal void ConvertToCurrentZone()
	{
		ConvertToZone(ServerApplication.CurrentUrlZone);
	}

	internal void ConvertToZone(SPUrlZone zone)
	{
		PostImageUri = MBUtilities.DeserializeUrlFromStorage(PostImageUri, zone);
		PostSourceUri = MBUtilities.DeserializeUrlFromStorage(PostSourceUri, zone);
		if (MediaLink != null)
		{
			MediaLink.ConvertToZone(zone);
		}
	}
}
