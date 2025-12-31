using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestFeed", ServerTypeId = "81C08601-C142-4364-B182-7A0B1052D341", ObjectUrlPathPropertyName = "Microsoft.Office.Server.Social.SocialRestResourceUrlPath.GetUrlPath")]
public class SPSocialRestFeed
{
	public RESTFeedResourceType FeedType { get; internal set; }

	public SPSocialRestActor SocialRestActor { get; internal set; }

	public SPSocialRestThread SocialRestThread { get; internal set; }

	public SPSocialFeedManager SocialFeedManager => SocialRestActor.SocialRestFeedManager.SocialFeedManager;

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialFeed SocialFeed { get; internal set; }

	[ClientCallable]
	public SPSocialRestFeed()
	{
		SocialRestActor = new SPSocialRestActor();
	}

	internal SPSocialRestFeed(SPSocialRestActor socialRestActor)
	{
		SocialRestActor = socialRestActor;
	}

	[ClientCallableMethod(Name = "Post", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread Post([ClientCallableParameter(Name = "restCreationData", RESTfulParameterSource = RESTfulParameterSource.Default)] SPSocialRestPostCreationData restCreationData)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Feed/Post Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialRestThread = new SPSocialRestThread(SocialRestActor);
				if (restCreationData == null)
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "restCreationData"));
				}
				if (restCreationData.ID != null)
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "restCreationData.ID"));
				}
				if (restCreationData.PostCreationData != null && string.IsNullOrEmpty(restCreationData.PostCreationData.ContentText))
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "restCreationData.PostCreationData.ContentText"));
				}
				string targetId = null;
				if (SocialRestActor.ItemHasUriComponent)
				{
					targetId = SocialRestActor.FollowableItem;
				}
				SocialRestThread.SocialThread = SocialFeedManager.CreatePost(targetId, restCreationData.PostCreationData);
				return SocialRestThread;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200335u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.Post Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "ClearUnReadMentionCount", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFeed ClearUnReadMentionCount([ClientCallableParameter(Name = "feedOptions", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialFeedOptions feedOptions)
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("CleaUnReadMentionCount Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource);
			SocialRestActor.EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "ClearUnReadMentionCount"));
			if (rESTMonitor.IsPassthruResource("ClearUnReadMentionCount"))
			{
				throw new SocialRestInvalidClientQueryException();
			}
			if (!rESTMonitor.IsParentChildResource("Mentionfeed", "ClearUnReadMentionCount"))
			{
				throw new SocialRestInvalidClientQueryException();
			}
			if (feedOptions != null && !SPSocialRestActor.IsNullorEmptyFeedOptions(feedOptions))
			{
				throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "feedOptions"));
			}
			SPSocialFeedOptions options = ((feedOptions != null) ? feedOptions : new SPSocialFeedOptions());
			bool clearUnreadMentions = true;
			SocialFeed = SocialFeedManager.GetMentions(clearUnreadMentions, options);
			return this;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200336u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeed.ClearUnReadMentionCount Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}
}
