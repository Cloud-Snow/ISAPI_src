using System;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.Microfeed;

internal class MicroBlogLimits
{
	internal static int MaxContentLength = 10000;

	internal static int MaxAttachmentsPerRootPost = 1;

	internal static int MaxAttachmentsPerReply = 0;

	internal static int MaxThreadsPerCollection = 20;

	internal static int MaxMentionsPerReply = 6;

	internal static int IncrementalSPReqsPerMentions = 5;

	internal static bool AsyncRefsSupported = false;

	internal static int MaxTagsPerPost = 6;

	internal static int MaxRefThreadLookups = 20;

	internal static int MaxRepliesPerThread = 100;

	internal static int MinRepliesPerThread = 2;

	internal static int MaxLikersInResponse = 3;

	internal static int LimPostLikers = 10000;

	internal static int MaxSitePostLikers = 10;

	internal static int LimFeedCacheLikers = 3;

	internal static int MaxFeedCacheLikers = 10;

	internal static int MaxLikedPosts = 1000;

	internal static int MaxCacheItemsPerEntity = 100;

	internal static int CacheLookupTimeout_s = 0;

	internal static int CacheLookupTimeout_ms = 500;

	internal static TimeSpan cacheLookupTimeout = new TimeSpan(0, 0, 0, CacheLookupTimeout_s, CacheLookupTimeout_ms);

	internal static int MaxFollowedColleagues = 500;

	internal static int MaxFollowedDocuments = 500;

	internal static int MaxFollowedTags = 500;

	internal static int MaxUpdateRetryAttempts = 12;

	internal static int MaxAttachmentSize = 26214400;

	internal static int MaxAttachmentsPerItem => Math.Max(MaxAttachmentsPerRootPost, MaxAttachmentsPerReply);

	internal static int MaxCacheTotalItems => checked(MaxThreadsPerCollection * MaxRepliesPerThread);

	internal static TimeSpan CacheLookupTimeout => cacheLookupTimeout;

	internal static int MaxFollowedEntities => checked(MaxFollowedColleagues + MaxFollowedDocuments);

	internal static void SetLimitsFromUPA(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upa)
	{
		if (upa != null)
		{
			if (upa.FeedCacheMaxPostLength != 0)
			{
				MaxContentLength = upa.FeedCacheMaxPostLength;
			}
			if (upa.FeedCacheMaxPostMentions != 0)
			{
				MaxMentionsPerReply = upa.FeedCacheMaxPostMentions;
			}
			if (upa.FeedCacheMaxPostTags != 0)
			{
				MaxTagsPerPost = upa.FeedCacheMaxPostTags;
			}
			if (upa.FeedCacheSPRequestsPerMention != 0)
			{
				IncrementalSPReqsPerMentions = upa.FeedCacheSPRequestsPerMention;
			}
			AsyncRefsSupported = upa.FeedCacheRefPostsAsync;
			cacheLookupTimeout = new TimeSpan(0, 0, 0, 0, upa.FeedCacheLookupTimeoutMs);
		}
	}

	internal static int MaxAttachments(MicroBlogType type)
	{
		return type switch
		{
			MicroBlogType.RootPost => MaxAttachmentsPerRootPost, 
			MicroBlogType.ReplyPost => MaxAttachmentsPerReply, 
			_ => 0, 
		};
	}
}
