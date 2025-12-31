using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedThread", ServerTypeId = "17F3CD67-1BF6-42C3-992B-ABFAB74ED3AC", ValueObject = true)]
[Obsolete("Please use SPSocialThread instead", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMicrofeedThread
{
	private MicroBlogEntity m_mbThreadOwner;

	private MicroBlogEntity m_mbCurrentUser;

	private SPMicrofeedRetrievalOptions m_RetrievalOptions;

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedStatusCode Status { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Identifier { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedPost RootPost { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedPost RefRoot { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedPost RefReply { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPMicrofeedPostCollection Replies { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanReply { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanLike { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanFollowUp { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanHaveAttachments { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool RenderPostAuthorImage { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool SmallImageSizePreferred { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public long DefinitionId { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string DefinitionName { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int ReplyCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool Locked { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int OwnerIndex { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public List<MicroBlogEntity> MicrofeedEntities { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public List<SPMicrofeedDataLink> DataLinks { get; internal set; }

	internal MicroBlogEntity ThreadOwner => m_mbThreadOwner;

	internal MicroBlogEntity CurrentUser => m_mbCurrentUser;

	internal SPMicrofeedRetrievalOptions RetrievalOptions => m_RetrievalOptions;

	internal int AddMicroBlogEntity(MicroBlogEntity mfEntity)
	{
		int num = -1;
		if ((num = MicrofeedEntities.FindIndex((MicroBlogEntity item) => item == mfEntity)) < 0)
		{
			MicrofeedEntities.Add(mfEntity);
			num = checked(MicrofeedEntities.Count - 1);
		}
		return num;
	}

	internal int AddDataLink(SPMicrofeedDataLink mfDataLink)
	{
		int num = -1;
		if ((num = DataLinks.FindIndex((SPMicrofeedDataLink item) => item == mfDataLink)) < 0)
		{
			DataLinks.Add(mfDataLink);
			num = checked(DataLinks.Count - 1);
		}
		return num;
	}

	internal SPMicrofeedThread(SPMicrofeedRetrievalOptions retrievalOptions)
		: this(retrievalOptions.ThreadOwner, retrievalOptions.CurrentUser)
	{
		m_RetrievalOptions = retrievalOptions;
	}

	internal SPMicrofeedThread(MicroBlogEntity mbThreadOwner)
		: this(mbThreadOwner, mbThreadOwner)
	{
	}

	internal SPMicrofeedThread(MicroBlogEntity mbThreadOwner, MicroBlogEntity mbCurrentUser)
		: this()
	{
		m_mbThreadOwner = mbThreadOwner;
		m_mbCurrentUser = mbCurrentUser;
		m_RetrievalOptions = new SPMicrofeedRetrievalOptions(mbCurrentUser, mbThreadOwner);
		m_RetrievalOptions.ContentFormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders;
		m_RetrievalOptions.IncludedTypes = MicroBlogType.MyAllPosts;
	}

	public SPMicrofeedThread()
	{
		RootPost = null;
		Status = SPMicrofeedStatusCode.Success;
		Replies = new SPMicrofeedPostCollection();
		MicrofeedEntities = new List<MicroBlogEntity>();
		DataLinks = new List<SPMicrofeedDataLink>();
	}

	public static SPMicrofeedThread ToServer(MicrofeedThread clientObj)
	{
		SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread();
		if (clientObj != null)
		{
			sPMicrofeedThread.CanHaveAttachments = clientObj.CanHaveAttachments;
			sPMicrofeedThread.CanLike = clientObj.CanLike;
			sPMicrofeedThread.CanFollowUp = clientObj.CanFollowUp;
			sPMicrofeedThread.CanReply = clientObj.CanReply;
			if (clientObj.DataLinks != null)
			{
				foreach (MicrofeedDataLink dataLink in clientObj.DataLinks)
				{
					sPMicrofeedThread.AddDataLink(SPMicrofeedDataLink.ToServer(dataLink));
				}
			}
			sPMicrofeedThread.DefinitionId = clientObj.DefinitionId;
			sPMicrofeedThread.DefinitionName = clientObj.DefinitionName;
			sPMicrofeedThread.Identifier = clientObj.Identifier;
			sPMicrofeedThread.Locked = clientObj.Locked;
			if (clientObj.MicrofeedEntities != null)
			{
				foreach (Microsoft.SharePoint.Client.Microfeed.MicroBlogEntity microfeedEntity in clientObj.MicrofeedEntities)
				{
					sPMicrofeedThread.AddMicroBlogEntity(MicroBlogEntity.ToServer(microfeedEntity));
				}
			}
			sPMicrofeedThread.RefReply = SPMicrofeedPost.ToServer(clientObj.RefReply);
			sPMicrofeedThread.RefRoot = SPMicrofeedPost.ToServer(clientObj.RefRoot);
			sPMicrofeedThread.RenderPostAuthorImage = clientObj.RenderPostAuthorImage;
			sPMicrofeedThread.Replies = SPMicrofeedPostCollection.ToServer(clientObj.Replies);
			sPMicrofeedThread.ReplyCount = clientObj.ReplyCount;
			sPMicrofeedThread.RootPost = SPMicrofeedPost.ToServer(clientObj.RootPost);
			sPMicrofeedThread.SmallImageSizePreferred = clientObj.SmallImageSizePreferred;
			sPMicrofeedThread.Status = (SPMicrofeedStatusCode)clientObj.Status;
		}
		return sPMicrofeedThread;
	}

	internal void SetAsDigest()
	{
		Replies.Clear();
		if (m_RetrievalOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.None)
		{
			m_RetrievalOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed;
		}
		SetRootPost(RootPost);
	}

	internal void NewRootPost(SPMicrofeedPostOptions mfPostOptions)
	{
		ULS.SendTraceTag(6588628u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin NewRootPost(SPMicrofeedPostOptions mfPostOptions)");
		mfPostOptions.PostType = (mfPostOptions.PostDefinition.IsNotification ? MicroBlogType.RefMention : MicroBlogType.RootPost);
		mfPostOptions.CurrentUser = m_mbCurrentUser;
		mfPostOptions.ThreadOwner = m_mbThreadOwner;
		ULS.SendTraceTag(6588629u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin create new SPMicrofeedPost object");
		SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost(mfPostOptions);
		ULS.SendTraceTag(6588630u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End create new SPMicrofeedPost object");
		mfPostOptions.ThreadOwner = sPMicrofeedPost.RootPostOwner;
		AddUsersToPeopleList(sPMicrofeedPost, mfPostOptions);
		sPMicrofeedPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Post;
		Status = sPMicrofeedPost.Commit();
		SetRootPost(sPMicrofeedPost);
		ULS.SendTraceTag(6588631u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End NewRootPost(SPMicrofeedPostOptions mfPostOptions)");
	}

	internal bool NewReferenceRootPost(SPMicrofeedPostOptions postOptions)
	{
		SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost(postOptions);
		sPMicrofeedPost.RefRoot = postOptions.RefRoot;
		sPMicrofeedPost.RefReply = postOptions.RefReply;
		SPMicrofeedPost sPMicrofeedPost2 = ((postOptions.RefReply != null) ? postOptions.RefReply : postOptions.RefRoot);
		if (sPMicrofeedPost2 != null)
		{
			sPMicrofeedPost.ReferenceID = sPMicrofeedPost2.ID;
			sPMicrofeedPost.UniqueID = sPMicrofeedPost2.UniqueID;
		}
		SPMicrofeedPost refRoot = sPMicrofeedPost.RefRoot;
		if (refRoot != null && refRoot.RootPostOwner != null && refRoot.RootPostOwner.PersonalURI != null)
		{
			sPMicrofeedPost.RemoteLocation = refRoot.RootPostOwner.PersonalURI.AbsoluteUri;
		}
		sPMicrofeedPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Post;
		bool result = sPMicrofeedPost.Commit() == SPMicrofeedStatusCode.Success;
		SetRootPost(sPMicrofeedPost);
		return result;
	}

	internal bool FetchRootPost(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, bool forUpdate = false)
	{
		if (RootPost == null)
		{
			if (m_mbThreadOwner.Status == SPMicrofeedStatusCode.InsufficientPermissions)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
			}
			if (MicroBlogEntity.HasPersistedPubfeed(m_mbThreadOwner))
			{
				RootPost = m_mbThreadOwner.GetPublishedFeed().GetMicrofeedPost(m_RetrievalOptions, identifier.RootPostId, forUpdate);
			}
			else
			{
				SetRootPost(m_mbThreadOwner.GetConsolidatedFeed().GetMicrofeedPost(m_RetrievalOptions, identifier.PostUniqueId.ToString("N")));
			}
			Identifier = RootPost.ID;
		}
		return true;
	}

	internal void SetRootPost(SPMicrofeedPost rootPostItem)
	{
		RootPost = rootPostItem;
		m_mbThreadOwner = RootPost.RootPostOwner;
		if (RootPost.MicroBlogType != MicroBlogType.ReplyPost)
		{
			ProcessRefPosts();
		}
		AddAccountNamesToUserDictionary(RootPost);
		Identifier = RootPost.ID;
	}

	internal void SetThreadID(SPMicrofeedPost mbPost)
	{
		if (mbPost.Author.EntityType == MicroBlogEntityType.User)
		{
			Identifier = MBUtilities.ToPostIdentifier(mbPost.RootPostOwner, mbPost.RootPostUniqueID, mbPost.RootPostID, mbPost.RootPostID);
		}
		else
		{
			Identifier = MBUtilities.ToPostIdentifier(mbPost.RootPostOwner, mbPost.RootPostOwner.UniqueID, 0, 0);
		}
	}

	internal void AddReply(SPMicrofeedPost mbReply)
	{
		if (mbReply != null)
		{
			if (Replies.Contains(mbReply))
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorDuplicateMessageId);
			}
			AddAccountNamesToUserDictionary(mbReply);
			if (RootPost != null && RootPost.Locked)
			{
				mbReply.LockPost(systemLock: true);
			}
			else if (RootPost != null && !RootPost.Locked)
			{
				mbReply.UnLockPost(systemUnLock: true);
			}
			Replies.Add(mbReply);
		}
	}

	internal void NewReply(SPMicrofeedPostOptions mfPostOptions)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.NewReply"))
		{
			if (!RootPost.Definition.CanReply)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidReplyRequest);
			}
			if (RootPost.Locked)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidReplyRequest);
			}
			if (RootPost.ReplyCount >= 100)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidReplyRequest_MaxRepliesPerRootPost_LimitReached);
			}
			mfPostOptions.PostType = MicroBlogType.ReplyPost;
			mfPostOptions.CurrentUser = m_mbCurrentUser;
			mfPostOptions.RootPost = RootPost;
			mfPostOptions.ThreadOwner = m_mbThreadOwner;
			SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost(mfPostOptions);
			AddUsersToPeopleList(sPMicrofeedPost, mfPostOptions);
			sPMicrofeedPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.PostReply;
			Status = sPMicrofeedPost.Commit();
			if (Status == SPMicrofeedStatusCode.Success)
			{
				RootPost.NewReply = sPMicrofeedPost;
				RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UpdateDigest;
				RootPost.Commit();
				m_RetrievalOptions.IsPublicView = false;
				m_RetrievalOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed;
				SetRootPost(RootPost);
			}
		}
	}

	internal void DeleteRefLikePostOnUnlike(string targetPostID)
	{
		if (!MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
		{
			return;
		}
		using (new SPMonitoredScope("SPMicrofeedThread.DeleteRefLikePostOnUnlike"))
		{
			try
			{
				string strQuery = string.Format(CultureInfo.InvariantCulture, "<Where><And><Eq><FieldRef Name=\"ReferenceID\"/><Value Type=\"Text\">{0}</Value></Eq><Eq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{1}</Value></Eq></And></Where>", new object[2] { targetPostID, 8 });
				IEnumerable<SPMicrofeedPost> publishedMicroBlogItems = CurrentUser.GetPublishedFeed().GetPublishedMicroBlogItems(m_RetrievalOptions, strQuery);
				SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(m_mbCurrentUser);
				foreach (SPMicrofeedPost item in publishedMicroBlogItems)
				{
					sPMicrofeedThread.DeletePost(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(item.ID, m_mbCurrentUser));
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1320395u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeleteRefLikePostOnUnlike: exception deleting reflike {0} by{1} : {2).", targetPostID, m_mbThreadOwner.AccountName, ex.ToString());
			}
		}
	}

	internal void DeletePost(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.DeletePost ID:" + identifier.Identifier))
		{
			try
			{
				SPMicrofeedPost sPMicrofeedPost = null;
				try
				{
					sPMicrofeedPost = m_mbThreadOwner.GetPublishedFeed().GetMicrofeedPost(m_RetrievalOptions, identifier.PostId);
					ULS.SendTraceTag(2159106u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThread.DeletePost obtained post from Pub Feed:[{0}], Identifier:[{1}]", CurrentUser.AccountName, identifier.Identifier);
				}
				catch (MicrofeedException ex)
				{
					ULS.SendTraceTag(2159107u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost User exception when retrieving post from pub feed:[{0}], Identifier:[{1}], Exception:[{2}]", CurrentUser.AccountName, identifier.Identifier, ex.ToString());
					if (ex.Status == SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem)
					{
						try
						{
							ULS.SendTraceTag(2159108u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost User error fetching item from pub feed, so delete from cache:[{0}], Identifier:[{1}], Exception:[{2}]", CurrentUser.AccountName, identifier.Identifier, ex.ToString());
							if (identifier.IsRootPostIdentifier)
							{
								m_mbThreadOwner.GetConsolidatedFeed().DeletePost(identifier.PostUniqueId.ToString("N"));
							}
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(2159109u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost Failed to delete from the cache and failed to find in pub feed:[{0}], Identifier:[{1}], Exception:[{2}]", CurrentUser.AccountName, identifier.Identifier, ex2.ToString());
						}
					}
					throw;
				}
				bool flag = false;
				if (!sPMicrofeedPost.CanDelete && SPTenantAdmin.IsCurrentUserTenantAdministrator())
				{
					flag = true;
				}
				if (sPMicrofeedPost.CanDelete || flag)
				{
					if ((sPMicrofeedPost.MicroBlogType & MicroBlogType.MyRootPosts) != MicroBlogType.None)
					{
						m_mbThreadOwner.GetPublishedFeed().DeleteMicroBlogItem(sPMicrofeedPost.PostID, sPMicrofeedPost.ElevateToDelete || flag);
						ULS.SendTraceTag(2159110u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThread.DeletePost successfully deleted root from the pub feed:[{0}], Identifier:[{1}]", CurrentUser.AccountName, identifier.Identifier);
						try
						{
							if (sPMicrofeedPost.MicroBlogType == MicroBlogType.RootPost && sPMicrofeedPost.ReplyCount > 0)
							{
								string strQuery = string.Format(CultureInfo.InvariantCulture, "<Where><And><Eq><FieldRef Name=\"RootPostID\"/><Value Type=\"String\">{0}</Value></Eq><Eq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{1}</Value></Eq></And></Where>", new object[2] { sPMicrofeedPost.RootPostID, 4 });
								m_mbThreadOwner.GetPublishedFeed().DeleteMicroBlogItems(strQuery, sPMicrofeedPost.ElevateToDelete);
								Replies.Clear();
								ULS.SendTraceTag(2159111u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThread.DeletePost successfully deleted replies:[{0}], Identifier:[{1}]", CurrentUser.AccountName, identifier.Identifier);
							}
						}
						catch (Exception ex3)
						{
							ULS.SendTraceTag(2159112u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost failed to delete the replies:[{0}], Identifier:[{1}], Exception:[{2}]", CurrentUser.AccountName, identifier.Identifier, ex3.ToString());
						}
						RootPost = null;
						m_mbThreadOwner.GetConsolidatedFeed().DeletePost(sPMicrofeedPost);
						ULS.SendTraceTag(2159113u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThread.DeletePost successfully deleted root from the cache:[{0}], Identifier:[{1}]", CurrentUser.AccountName, identifier.Identifier);
						return;
					}
					FetchRootPost(identifier, forUpdate: true);
					if (RootPost != null)
					{
						m_mbThreadOwner.GetPublishedFeed().DeleteMicroBlogItem(sPMicrofeedPost.PostID, sPMicrofeedPost.ElevateToDelete || flag);
						RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.DeleteById;
						RootPost.PostToDelete = sPMicrofeedPost;
						RootPost.Commit(bRetainModifiedTime: true);
						MicroBlogEntity author = sPMicrofeedPost.Author;
						if (!MicroBlogEntity.IsNullOrPlaceholder(author))
						{
							author.GetConsolidatedFeed().DeletePost(sPMicrofeedPost);
						}
						author = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier("CompanyFeed");
						if (!MicroBlogEntity.IsNullOrPlaceholder(author))
						{
							author.GetConsolidatedFeed().DeletePost(sPMicrofeedPost);
						}
						SetAsDigest();
					}
				}
				else
				{
					Status = SPMicrofeedStatusCode.MicroBlogDeletionError_NotOwner;
					ULS.SendTraceTag(2159114u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost User cannot delete post:[{0}], Identifier:[{1}]", CurrentUser.AccountName, identifier.Identifier);
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1578251u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThread.DeletePost User:[{0}], Identifier:[{1}], Exception:[{2}]", CurrentUser.AccountName, identifier.Identifier, ex4.ToString());
				throw;
			}
		}
	}

	internal void LockThread(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLockOperation lockOp)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.LockThread"))
		{
			SPMicrofeedPost microfeedPost = m_mbThreadOwner.GetPublishedFeed().GetMicrofeedPost(m_RetrievalOptions, identifier.PostId);
			if (microfeedPost.CanLock)
			{
				if ((microfeedPost.MicroBlogType & MicroBlogType.MyRootPosts) != MicroBlogType.None)
				{
					if (lockOp == Microsoft.Office.Server.Microfeed.SPMicrofeedLockOperation.Lock)
					{
						if (microfeedPost.Locked)
						{
							Status = SPMicrofeedStatusCode.InvalidLockRequest_AlreadyMarkedAsLocked;
							return;
						}
						microfeedPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Lock;
					}
					else
					{
						if (!microfeedPost.Locked)
						{
							Status = SPMicrofeedStatusCode.InvalidUnLockRequest_AlreadyMarkedAsUnLocked;
							return;
						}
						microfeedPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLock;
					}
					Status = microfeedPost.Commit(bRetainModifiedTime: true);
				}
				else
				{
					Status = SPMicrofeedStatusCode.InvalidLockRequest_LockingNonRootPost;
				}
			}
			else
			{
				Status = SPMicrofeedStatusCode.InvalidLockRequest;
			}
		}
	}

	internal MicroBlogEntityCollection GetLikers(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, int nMax = 0)
	{
		MicroBlogEntityCollection microBlogEntityCollection = new MicroBlogEntityCollection(int.MaxValue);
		SPMicrofeedPost postByID = GetPostByID(identifier);
		checked
		{
			if (postByID != null)
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList likers = postByID.GetLikers(nMax);
				if (likers != null && likers.Count > 0)
				{
					for (int i = 0; i < likers.Count; i++)
					{
						string text = likers[i];
						if (!string.IsNullOrWhiteSpace(text))
						{
							CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(text);
						}
					}
					CurrentUser.UserDictionary.LookupUserProfiles(CurrentUser.ServiceContext);
					for (int j = 0; j < likers.Count; j++)
					{
						string text = likers[j];
						if (!string.IsNullOrWhiteSpace(text))
						{
							MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(text);
							if (!MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
							{
								microBlogEntityCollection.Add(microBlogEntity);
							}
						}
					}
				}
			}
			return microBlogEntityCollection;
		}
	}

	internal SPMicrofeedPost GetAndLikePostByID(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, string userAccountName, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation likeOp)
	{
		SPMicrofeedPost postByID = GetPostByID(identifier);
		if (!postByID.CanLike)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidLikeRequest);
		}
		if (likeOp == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like)
		{
			if (postByID.ParticipantList.Contains(userAccountName))
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidLikeRequest_AlreadyMarkedAsLiked);
			}
			AddUserToPeopleList(userAccountName, bRetainModifiedTime: true, postByID);
		}
		else
		{
			RemoveUserFromPeopleList(userAccountName, bRetainModifiedTime: true, postByID);
			DeleteRefLikePostOnUnlike(postByID.ID);
		}
		return postByID;
	}

	internal void AddUserToPeopleList(string userAccountName, bool bRetainModifiedTime, SPMicrofeedPost mbPost)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.AddUserToPeopleList"))
		{
			if (!MicroBlogEntity.HasPersistedPubfeed(m_mbThreadOwner))
			{
				mbPost.UserAddedToPeopleList(userAccountName);
				mbPost.Commit(bRetainModifiedTime);
				return;
			}
			mbPost.PeopleListUserName = userAccountName;
			mbPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like;
			if (mbPost.Commit(bRetainModifiedTime) == SPMicrofeedStatusCode.Success && (mbPost.MicroBlogType & MicroBlogType.ReplyPost) != MicroBlogType.None)
			{
				RootPost.RefPost = mbPost;
				RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.ReferencePosts;
				RootPost.Commit(bRetainModifiedTime);
			}
		}
	}

	internal void RemoveUserFromPeopleList(string userAccountName, bool bRetainModifiedTime, SPMicrofeedPost mbPost)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.RemoveUserFromPeopleList"))
		{
			if (!MicroBlogEntity.HasPersistedPubfeed(m_mbThreadOwner))
			{
				mbPost.UserDeletedFromPeopleList(userAccountName);
				mbPost.Commit(bRetainModifiedTime);
				return;
			}
			mbPost.PeopleListUserName = userAccountName;
			mbPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike;
			if (mbPost.Commit(bRetainModifiedTime) == SPMicrofeedStatusCode.Success && (mbPost.MicroBlogType & MicroBlogType.ReplyPost) != MicroBlogType.None)
			{
				RootPost.RefPost = mbPost;
				RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.ReferencePosts;
				RootPost.Commit(bRetainModifiedTime);
			}
		}
	}

	internal SPMicrofeedPost GetPostByID(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier)
	{
		FetchRootPost(identifier);
		if (RootPost.PostID != identifier.PostId && RootPost.ReplyCount > 0)
		{
			SPMicrofeedPost microfeedPost = m_mbThreadOwner.GetPublishedFeed().GetMicrofeedPost(m_RetrievalOptions, identifier.PostId);
			AddReply(microfeedPost);
			return Replies[0];
		}
		return RootPost;
	}

	internal void FetchReplies(int mbRepliesCount)
	{
		using (new SPMonitoredScope("SPMicrofeedThread.FetchReplies"))
		{
			if (RootPost.MicroBlogType != MicroBlogType.RootPost)
			{
				return;
			}
			Replies.Clear();
			List<SPMicrofeedPost> list = FetchRootPostReplies(mbRepliesCount, RootPost.PostID, m_RetrievalOptions, m_mbThreadOwner);
			foreach (SPMicrofeedPost item in list)
			{
				AddReply(item);
			}
		}
	}

	internal static List<SPMicrofeedPost> FetchRootPostReplies(int mbRepliesCount, int rootPostId, SPMicrofeedRetrievalOptions retOptions, MicroBlogEntity threadOwner)
	{
		string strQuery = string.Format(CultureInfo.InvariantCulture, "<Where><And><Eq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{0}</Value></Eq><Eq><FieldRef Name=\"RootPostID\"/><Value Type=\"Integer\">{1}</Value></Eq></And></Where><OrderBy><FieldRef Name=\"Modified\" Ascending=\"False\"/></OrderBy>", new object[2] { 4, rootPostId });
		retOptions.IncludedTypes = MicroBlogType.ReplyPost;
		retOptions.ThreadCount = mbRepliesCount;
		return threadOwner.GetPublishedFeed().GetPublishedMicroBlogItems(retOptions, strQuery);
	}

	private void ProcessRefPosts()
	{
		if (RootPost.RefRoot == null && RootPost.RefReply == null)
		{
			return;
		}
		bool flag = (RootPost.MicroBlogType & MicroBlogType.RefPosts) != 0;
		bool flag2 = RootPost.MicroBlogType == MicroBlogType.RootPost;
		if (m_RetrievalOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed)
		{
			if (flag)
			{
				RefRoot = RootPost.RefRoot;
				RefReply = RootPost.RefReply;
			}
			else if (flag2)
			{
				if (RootPost.RefRoot != null)
				{
					AddReply(RootPost.RefRoot);
				}
				if (RootPost.RefReply != null)
				{
					AddReply(RootPost.RefReply);
				}
			}
		}
		else if (flag)
		{
			RefRoot = RootPost.RefRoot;
			RefReply = RootPost.RefReply;
			if (RootPost.RefReply != null)
			{
				AddReply(RootPost.RefReply);
			}
			if (RootPost.RefReply2 != null)
			{
				AddReply(RootPost.RefReply2);
			}
		}
		else if (flag2)
		{
			if (RootPost.RefRoot != null)
			{
				AddReply(RootPost.RefRoot);
			}
			if (RootPost.RefReply != null)
			{
				AddReply(RootPost.RefReply);
			}
		}
		RootPost.RefRoot = null;
		RootPost.RefReply = null;
		if (RefRoot != null)
		{
			AddAccountNamesToUserDictionary(RefRoot);
		}
		if (RefReply != null)
		{
			AddAccountNamesToUserDictionary(RefReply);
		}
	}

	internal void ResolveUserEntities(SPServiceContext callerContext)
	{
		RootPost.ResolveUserEntities(callerContext);
		if (RefRoot != null)
		{
			RefRoot.ResolveUserEntities(callerContext);
		}
		if (RefReply != null)
		{
			RefReply.ResolveUserEntities(callerContext);
		}
		Replies.ResolveUserEntities(callerContext);
	}

	private static void AddUsersToPeopleList(SPMicrofeedPost post, SPMicrofeedPostOptions postOptions)
	{
		if (postOptions.PeopleList == null || postOptions.PeopleList.Count <= 0)
		{
			return;
		}
		MicroBlogEntity currentUser = postOptions.CurrentUser;
		MicroBlogEntity microBlogEntity = null;
		foreach (string people in postOptions.PeopleList)
		{
			if (!string.IsNullOrWhiteSpace(people))
			{
				currentUser.UserDictionary.MBEntityFromEntityIdentifier(people);
			}
		}
		currentUser.UserDictionary.LookupUserProfiles(currentUser.ServiceContext);
		foreach (string people2 in postOptions.PeopleList)
		{
			if (!string.IsNullOrWhiteSpace(people2))
			{
				microBlogEntity = currentUser.UserDictionary.MBEntityFromEntityIdentifier(people2);
				if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
				{
					string text = string.Format(CultureInfo.InvariantCulture, "MicroFeedThread.AddUsersToPeopleList. Unable to locate user with account name : {0}", new object[1] { people2 });
					ULS.SendTraceTag(1869517u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, text);
					throw new MicrofeedException(SPMicrofeedStatusCode.InvalidUserAccount, text);
				}
				post.UserAddedToPeopleList(microBlogEntity.AccountName);
			}
		}
	}

	internal void UpdateThreadsForReturnToClient(SPMicrofeedContentFormattingOption formattingOptions = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders, bool useContentTemplateForRefs = true)
	{
		SetThreadAttributes();
		MicrofeedEntities.ForEach(delegate(MicroBlogEntity e)
		{
			e.ConvertToCurrentZone();
		});
		Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser sPMFPDTemplateParser = new Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser(this);
		sPMFPDTemplateParser.TemplatizePost(formattingOptions, RootPost, m_RetrievalOptions.ContentOnly);
		if (RefRoot != null)
		{
			sPMFPDTemplateParser.TemplatizePost(formattingOptions, RefRoot, m_RetrievalOptions.ContentOnly, useContentTemplateForRefs);
		}
		if (RefReply != null)
		{
			sPMFPDTemplateParser.TemplatizePost(formattingOptions, RefReply, m_RetrievalOptions.ContentOnly, useContentTemplateForRefs);
		}
		string prefixUrl = string.Empty;
		if (!SPMicrofeedManager.IsOsc(m_RetrievalOptions, m_RetrievalOptions.PubFeedType))
		{
			prefixUrl = ((!(CurrentUser.PersonalURI != null)) ? SPContext.Current.Site.Url : CurrentUser.PersonalURI.AbsoluteUri);
			MBUtilities.UpdatePostSourceUriToAbsoluteForFeed(RootPost, prefixUrl);
		}
		foreach (SPMicrofeedPost reply in Replies)
		{
			sPMFPDTemplateParser.TemplatizePost(formattingOptions, reply, m_RetrievalOptions.ContentOnly);
			MBUtilities.UpdatePostSourceUriToAbsoluteForFeed(reply, prefixUrl);
		}
	}

	private void SetThreadAttributes()
	{
		CanHaveAttachments = RootPost.CanHaveAttachments;
		CanLike = RootPost.CanLike;
		CanReply = RootPost.CanReply;
		DefinitionId = RootPost.DefinitionId;
		DefinitionName = RootPost.Definition.DefinitionName;
		RenderPostAuthorImage = RootPost.Definition.RenderPostAuthorImage;
		SmallImageSizePreferred = RootPost.Definition.SmallImageSizePreferred;
		ReplyCount = RootPost.ReplyCount;
		Locked = RootPost.Locked;
		CanFollowUp = RootPost.CanFollowUp;
		OwnerIndex = AddMicroBlogEntity(RootPost.RootPostOwner);
	}

	private void AddAccountNamesToUserDictionary(SPMicrofeedPost mbPost)
	{
		if (RetrievalOptions.ContentOnly)
		{
			return;
		}
		List<string> list = mbPost.ContentDataCollection.AccountNames();
		foreach (string item in list)
		{
			CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(item, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
		}
		for (int i = 0; i < mbPost.ParticipantList.Count; i = checked(i + 1))
		{
			CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(mbPost.ParticipantList[i], Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
		}
	}

	public override bool Equals(object obj)
	{
		if (!(obj is SPMicrofeedThread sPMicrofeedThread))
		{
			return false;
		}
		if (base.Equals(obj))
		{
			return Identifier == sPMicrofeedThread.Identifier;
		}
		return false;
	}

	public bool Equals(SPMicrofeedThread p)
	{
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

	public static bool operator ==(SPMicrofeedThread a, SPMicrofeedThread b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		return a.Identifier == b.Identifier;
	}

	public static bool operator !=(SPMicrofeedThread a, SPMicrofeedThread b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		return !(a.Identifier == b.Identifier);
	}
}
