using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestActor", ServerTypeId = "76F18988-E6D7-470C-9421-A221BE0B951C", ObjectUrlPathPropertyName = "Microsoft.Office.Server.Social.SocialRestResourceUrlPath.GetUrlPath")]
public class SPSocialRestActor
{
	public SPSocialRestFeedManager SocialRestFeedManager { get; internal set; }

	public SPSocialFeedManager SocialFeedManager => SocialRestFeedManager.SocialFeedManager;

	public bool IsMyResource { get; set; }

	public bool ItemHasUriComponent { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActor Me
	{
		get
		{
			if (SocialRestFeedManager != null)
			{
				return SocialRestFeedManager.SocialFeedManager.Owner;
			}
			SocialRestFeedManager = new SPSocialRestFeedManager();
			return SocialRestFeedManager.SocialFeedManager.Owner;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public string FollowableItem { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActor FollowableItemActor { get; internal set; }

	internal bool EnsureIsMyResource(string ExceptionText)
	{
		if (!IsMyResource)
		{
			ULS.SendTraceTag(2114910u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPSocialRestActor.EnsureIsMyResource: Resource Validation failed. Exception {0}", ExceptionText);
			throw new SociaRestResoureNotFoundException(ExceptionText);
		}
		return true;
	}

	internal static void ValidateFeedOptionsInputParameter(bool bTerminatingResource, SPSocialFeedOptions feedOptions)
	{
		bool flag = IsNullorEmptyFeedOptions(feedOptions);
		if (bTerminatingResource)
		{
			if (feedOptions == null)
			{
				throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "feedOptions"));
			}
		}
		else if (!flag)
		{
			throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "feedOptions"));
		}
	}

	internal static bool IsNullorEmptyFeedOptions(SPSocialFeedOptions feedOptions)
	{
		if (feedOptions == null)
		{
			return true;
		}
		SPSocialFeedOptions sPSocialFeedOptions = new SPSocialFeedOptions();
		bool result = false;
		if (sPSocialFeedOptions.MaxThreadCount == feedOptions.MaxThreadCount && sPSocialFeedOptions.NewerThan == feedOptions.NewerThan && sPSocialFeedOptions.OlderThan == feedOptions.OlderThan && sPSocialFeedOptions.SortOrder == feedOptions.SortOrder)
		{
			result = true;
		}
		return result;
	}

	[ClientCallable]
	public SPSocialRestActor()
	{
		SocialRestFeedManager = new SPSocialRestFeedManager();
		FollowableItem = SocialRestFeedManager.SocialFeedManager.Owner.AccountName;
	}

	internal SPSocialRestActor(SPSocialRestFeedManager socialRestFeedManager)
	{
		SocialRestFeedManager = socialRestFeedManager;
		FollowableItem = SocialRestFeedManager.SocialFeedManager.Owner.AccountName;
	}

	internal SPSocialRestActor(SPSocialRestFeedManager socialRestFeedManager, string followableItem, bool itemHasUriComponment)
	{
		SocialRestFeedManager = socialRestFeedManager;
		FollowableItem = followableItem;
		ItemHasUriComponent = itemHasUriComponment;
	}

	[ClientCallableMethod(Name = "Feed", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed Feed([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("Feed Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource);
			SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
			bool flag = !rESTMonitor.IsPassthruResource("Feed");
			ValidateFeedOptionsInputParameter(flag, feedOptions);
			if (flag)
			{
				sPSocialRestFeed.FeedType = RESTFeedResourceType.Feed;
				if (IsMyResource)
				{
					sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeed(SPSocialFeedType.Personal, feedOptions);
				}
				else
				{
					sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeedFor(FollowableItem, feedOptions);
				}
			}
			return sPSocialRestFeed;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114911u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.Feed Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "News", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed News([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("News Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "News"));
				SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
				sPSocialRestFeed.FeedType = RESTFeedResourceType.News;
				SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
				sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeed(SPSocialFeedType.News, options);
				return sPSocialRestFeed;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114912u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.News Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "TimelineFeed", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed TimelineFeed([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("TimelineFeed Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "TimelineFeed"));
				SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
				sPSocialRestFeed.FeedType = RESTFeedResourceType.Timeline;
				SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
				sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeed(SPSocialFeedType.Timeline, options);
				return sPSocialRestFeed;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114913u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.TimelineFeed Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "OrganizationFeed", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed OrganizationFeed([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("OrganizationFeed Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "OrganizationFeed"));
				SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
				sPSocialRestFeed.FeedType = RESTFeedResourceType.Everyone;
				SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
				sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeed(SPSocialFeedType.Everyone, options);
				return sPSocialRestFeed;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2470729u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.OrganizationFeed Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Likes", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed Likes([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Likes Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "Likes"));
				SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
				sPSocialRestFeed.FeedType = RESTFeedResourceType.Likes;
				SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
				sPSocialRestFeed.SocialFeed = SocialFeedManager.GetFeed(SPSocialFeedType.Likes, options);
				return sPSocialRestFeed;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200328u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.Likes Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "MentionFeed", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed MentionFeed([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("MentionFeed Resource", Microsoft.Office.Server.Social.RESTMonitorType.Default);
			EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "MentionFeed"));
			bool flag = !rESTMonitor.IsPassthruResource("MentionFeed");
			ValidateFeedOptionsInputParameter(flag, feedOptions);
			Microsoft.Office.Server.Social.RESTMonitorType monitorType = (flag ? Microsoft.Office.Server.Social.RESTMonitorType.ChildResource : Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource);
			using (new Microsoft.Office.Server.Social.RESTMonitor("MentionFeed Resource Relationship", monitorType))
			{
				SPSocialRestFeed sPSocialRestFeed = new SPSocialRestFeed(this);
				sPSocialRestFeed.FeedType = RESTFeedResourceType.Mentions;
				if (flag)
				{
					bool clearUnreadMentions = false;
					SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
					sPSocialRestFeed.SocialFeed = SocialFeedManager.GetMentions(clearUnreadMentions, options);
				}
				return sPSocialRestFeed;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114914u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.Mention Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "UnreadMentionCount", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public int UnreadMentionCount()
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("UnreadMentionCount Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "UnreadMentionCount"));
				return SocialFeedManager.GetUnreadMentionCount();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114915u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.UnreadMentionCount Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}
}
