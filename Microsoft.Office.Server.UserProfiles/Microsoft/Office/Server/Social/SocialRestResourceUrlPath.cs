using System;
using System.Web;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

public static class SocialRestResourceUrlPath
{
	private const string Root = "actor";

	public static Uri GetUrlPath(SPSocialRestFeedManager Manager)
	{
		return new Uri("social.feed", UriKind.Relative);
	}

	public static Uri GetUrlPath(SPSocialRestFollowingManager Manager)
	{
		return new Uri("social.following/my/following", UriKind.Relative);
	}

	public static Uri GetUrlPath(SPSocialRestActor Actor)
	{
		if (Actor != null)
		{
			if (Actor.IsMyResource)
			{
				return new Uri("social.feed/my", UriKind.Relative);
			}
			string text = HttpUtility.UrlEncode(Actor.FollowableItem);
			string uriString = "social.feed/actor(Item=@ai)/?@ai='" + text + "'";
			return new Uri(uriString, UriKind.Relative);
		}
		throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "Actor"));
	}

	public static Uri GetUrlPath(SPSocialRestFeed Feed)
	{
		if (Feed == null)
		{
			throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "Feed"));
		}
		if (Feed.SocialRestActor.IsMyResource)
		{
			return new Uri(Feed.FeedType switch
			{
				RESTFeedResourceType.Feed => "social.feed/my/feed", 
				RESTFeedResourceType.News => "social.feed/my/news", 
				RESTFeedResourceType.Likes => "social.feed/my/likes", 
				RESTFeedResourceType.Mentions => "social.feed/my/mentionfeed", 
				RESTFeedResourceType.Timeline => "social.feed/my/timelinefeed", 
				RESTFeedResourceType.Everyone => "social.feed/my/organizationfeed", 
				_ => throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "Feed.FeedType")), 
			}, UriKind.Relative);
		}
		RESTFeedResourceType feedType = Feed.FeedType;
		if (feedType == RESTFeedResourceType.Feed)
		{
			string text = "social.feed/actor(Item=@ai)/feed/";
			string text2 = HttpUtility.UrlEncode(Feed.SocialRestActor.FollowableItem);
			string uriString = text + "?@ai='" + text2 + "'";
			return new Uri(uriString, UriKind.Relative);
		}
		throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "Feed.FeedType"));
	}

	public static Uri GetUrlPath(SPSocialRestThread Thread)
	{
		if (Thread != null)
		{
			string text = HttpUtility.UrlEncode(Thread.ID);
			string uriString = "social.feed/post(ID=@ai)/?@ai='" + text + "'";
			return new Uri(uriString, UriKind.Relative);
		}
		throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "Thread"));
	}
}
