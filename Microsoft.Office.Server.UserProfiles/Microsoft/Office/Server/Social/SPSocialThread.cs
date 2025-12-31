using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialThread", ServerTypeId = "2219E58B-DDDF-4D04-8F7B-171151704CC1", ValueObject = true)]
public class SPSocialThread : Microsoft.Office.Server.Social.ISocialOperationResult
{
	[ClientCallableProperty(SetProperty = false)]
	public SPSocialThreadType ThreadType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Id { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int OwnerIndex { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri Permalink { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPost RootPost { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPost[] Replies { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActor[] Actors { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPostReference PostReference { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int TotalReplyCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialThreadAttributes Attributes { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialStatusCode Status { get; internal set; }

	internal static SPSocialThread Create(SPMicrofeedThread mfThread, bool createReferenceTargetDigest)
	{
		if (mfThread == null || mfThread.RootPost == null)
		{
			return null;
		}
		SPSocialThread sPSocialThread = new SPSocialThread();
		Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder = new Microsoft.Office.Server.Social.SPSocialActorArrayBuilder();
		sPSocialThread.ThreadType = GetThreadType(mfThread.RootPost.MicroBlogType, mfThread.RootPost.Definition.IsNotification);
		sPSocialThread.Id = mfThread.Identifier;
		sPSocialThread.OwnerIndex = actorArrayBuilder.GetOrAdd(mfThread.RootPost.RootPostOwner);
		sPSocialThread.Permalink = CreatePermalink(mfThread, sPSocialThread.ThreadType);
		sPSocialThread.RootPost = SPSocialPost.Create(mfThread, mfThread.RootPost, actorArrayBuilder);
		sPSocialThread.Replies = ((sPSocialThread.ThreadType == SPSocialThreadType.Normal) ? Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(mfThread.Replies, (SPMicrofeedPost reply) => SPSocialPost.Create(mfThread, reply, actorArrayBuilder)) : new SPSocialPost[0]);
		sPSocialThread.PostReference = ((sPSocialThread.ThreadType == SPSocialThreadType.Normal) ? null : SPSocialPostReference.Create(mfThread, actorArrayBuilder, createReferenceTargetDigest));
		sPSocialThread.TotalReplyCount = mfThread.ReplyCount;
		sPSocialThread.Actors = actorArrayBuilder.ToArray();
		sPSocialThread.SetAttributes(mfThread.RootPost);
		sPSocialThread.Status = SPSocialException.TranslateStatusCode(mfThread.Status);
		return sPSocialThread;
	}

	internal static SPSocialThread CreateReferenceTargetDigest(SPMicrofeedThread mfThread)
	{
		if (mfThread == null || mfThread.RefRoot == null)
		{
			return null;
		}
		SPSocialThread sPSocialThread = new SPSocialThread();
		Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder = new Microsoft.Office.Server.Social.SPSocialActorArrayBuilder();
		sPSocialThread.ThreadType = GetThreadType(mfThread.RefRoot.MicroBlogType, mfThread.RefRoot.Definition.IsNotification);
		sPSocialThread.Id = mfThread.RefRoot.ID;
		sPSocialThread.OwnerIndex = actorArrayBuilder.GetOrAdd(mfThread.RefRoot.RootPostOwner);
		sPSocialThread.Permalink = CreatePermalink(mfThread.RefRoot.RootPostOwner, mfThread.RefRoot.ID);
		sPSocialThread.RootPost = SPSocialPost.Create(mfThread, mfThread.RefRoot, actorArrayBuilder);
		sPSocialThread.Replies = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(mfThread.Replies, (SPMicrofeedPost reply) => SPSocialPost.Create(mfThread, reply, actorArrayBuilder));
		sPSocialThread.PostReference = null;
		sPSocialThread.TotalReplyCount = mfThread.RefRoot.ReplyCount;
		sPSocialThread.Actors = actorArrayBuilder.ToArray();
		sPSocialThread.SetAttributes(mfThread.RefRoot);
		sPSocialThread.Status = SPSocialStatusCode.OK;
		return sPSocialThread;
	}

	internal static SPSocialThread FromClient(SocialThread thread)
	{
		if (thread != null)
		{
			SPSocialThread sPSocialThread = new SPSocialThread();
			sPSocialThread.ThreadType = (SPSocialThreadType)thread.ThreadType;
			sPSocialThread.Id = thread.Id;
			sPSocialThread.OwnerIndex = thread.OwnerIndex;
			sPSocialThread.Permalink = MBUtilities.StringToUri(thread.Permalink);
			sPSocialThread.RootPost = SPSocialPost.FromClient(thread.RootPost);
			sPSocialThread.Replies = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(thread.Replies, SPSocialPost.FromClient);
			sPSocialThread.Actors = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(thread.Actors, SPSocialActor.FromClient);
			sPSocialThread.PostReference = SPSocialPostReference.FromClient(thread.PostReference);
			sPSocialThread.TotalReplyCount = thread.TotalReplyCount;
			sPSocialThread.Attributes = (SPSocialThreadAttributes)thread.Attributes;
			sPSocialThread.Status = (SPSocialStatusCode)thread.Status;
			return sPSocialThread;
		}
		return null;
	}

	internal void ProcessCrossDomainImages()
	{
		if (RootPost != null)
		{
			RootPost.ProcessCrossDomainImages();
		}
		if (Replies != null)
		{
			Array.ForEach(Replies, delegate(SPSocialPost reply)
			{
				reply.ProcessCrossDomainImages();
			});
		}
		if (PostReference != null)
		{
			PostReference.ProcessCrossDomainImages();
		}
	}

	private static SPSocialThreadType GetThreadType(MicroBlogType mbType, bool isNotificationPost = false)
	{
		switch (mbType)
		{
		case MicroBlogType.RefLike:
			return SPSocialThreadType.LikeReference;
		case MicroBlogType.RefReply:
			return SPSocialThreadType.ReplyReference;
		case MicroBlogType.RefMention:
			if (!isNotificationPost)
			{
				return SPSocialThreadType.MentionReference;
			}
			break;
		}
		if (mbType == MicroBlogType.RefTag)
		{
			return SPSocialThreadType.TagReference;
		}
		return SPSocialThreadType.Normal;
	}

	private static Uri CreatePermalink(SPMicrofeedThread mfThread, SPSocialThreadType threadType)
	{
		Uri result = null;
		if (threadType != SPSocialThreadType.Normal)
		{
			if (mfThread.RefRoot != null)
			{
				result = CreatePermalink(mfThread.RefRoot.RootPostOwner, mfThread.RefRoot.ID);
			}
		}
		else if (mfThread.RootPost.Definition != null && mfThread.RootPost.Definition.PersistToPublishedFeed)
		{
			result = CreatePermalink(mfThread.RootPost.RootPostOwner, mfThread.Identifier);
		}
		return result;
	}

	private static Uri CreatePermalink(MicroBlogEntity mbOwnerEntity, string threadId)
	{
		Uri result = null;
		if (mbOwnerEntity != null && !string.IsNullOrEmpty(threadId))
		{
			if (mbOwnerEntity.EntityType == MicroBlogEntityType.User)
			{
				if (!string.IsNullOrEmpty(mbOwnerEntity.MySiteHostUrl))
				{
					result = CreatePermalink(mbOwnerEntity.MySiteHostUrl, "ThreadView.aspx", threadId);
				}
			}
			else if (mbOwnerEntity.EntityType == MicroBlogEntityType.Site && mbOwnerEntity.EntityURI != null)
			{
				result = CreatePermalink(mbOwnerEntity.EntityURI.AbsoluteUri, "newsfeed.aspx", threadId);
			}
		}
		return result;
	}

	private static Uri CreatePermalink(string baseUrl, string pageName, string threadId)
	{
		return new Uri(UrlUtility.EnsureTrailingSlash(baseUrl) + pageName + "?ThreadID=" + threadId);
	}

	private void SetAttributes(SPMicrofeedPost mfRootPost)
	{
		SPSocialThreadAttributes sPSocialThreadAttributes = SPSocialThreadAttributes.None;
		if (TotalReplyCount > Replies.Length)
		{
			sPSocialThreadAttributes |= SPSocialThreadAttributes.IsDigest;
		}
		if (mfRootPost.CanReply)
		{
			sPSocialThreadAttributes |= SPSocialThreadAttributes.CanReply;
		}
		if (mfRootPost.CanLock)
		{
			sPSocialThreadAttributes |= SPSocialThreadAttributes.CanLock;
		}
		if (mfRootPost.Locked)
		{
			sPSocialThreadAttributes |= SPSocialThreadAttributes.IsLocked;
		}
		if (TotalReplyCount >= 100)
		{
			sPSocialThreadAttributes |= SPSocialThreadAttributes.ReplyLimitReached;
		}
		Attributes = sPSocialThreadAttributes;
	}

	void Microsoft.Office.Server.Social.ISocialOperationResult.PostProcess()
	{
		SPContext current = SPContext.Current;
		if (current != null && current.Site.WebApplication.CrossDomainPhotosEnabled)
		{
			ProcessCrossDomainImages();
		}
	}
}
