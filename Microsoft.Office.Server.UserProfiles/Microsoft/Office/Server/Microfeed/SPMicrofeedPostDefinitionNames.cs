using System.Runtime.InteropServices;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostDefinitionNames", ServerTypeId = "8671ECEA-80A2-4C7F-820C-8364E622BE51", ValueObject = true)]
[StructLayout(LayoutKind.Sequential, Size = 1)]
public struct SPMicrofeedPostDefinitionNames
{
	public const string UserPost = "Microsoft.SharePoint.Microfeed.UserPost";

	public const string ReferenceReplyPost = "Microsoft.SharePoint.Microfeed.ReferenceReplyPost";

	public const string ReferenceLikePost = "Microsoft.SharePoint.Microfeed.ReferenceLikePost";

	public const string ReferenceMentionPost = "Microsoft.SharePoint.Microfeed.ReferenceMentionPost";

	public const string ContentModifiedPost = "Microsoft.SharePoint.Microfeed.ContentModifiedPost";

	public const string O14ActivityFeedEvent = "Microsoft.SharePoint.Microfeed.O14ActivityFeedEvent";

	public const string ColleagueFollowing = "Microsoft.SharePoint.Microfeed.ColleagueFollowing";

	public const string ShareDocumentFollowingPost = "Microsoft.SharePoint.Microfeed.SharedDocumentFollowerPost";

	public const string ContentFollowingPost = "Microsoft.SharePoint.Microfeed.ContentFollowingPost";

	public const string NewBlogPost = "Microsoft.SharePoint.Microfeed.NewBlogPost";

	public const string NewDiscussionPost = "Microsoft.SharePoint.Microfeed.NewDiscussionPost";

	public const string NewDiscussionReply = "Microsoft.SharePoint.Microfeed.NewDiscussionReply";

	public const string CommunityBestReply = "Microsoft.SharePoint.Microfeed.CommunityBestReply";

	public const string CommunityLevelChange = "Microsoft.SharePoint.Microfeed.CommunityLevelChange";

	public const string CommunityNewMember = "Microsoft.SharePoint.Microfeed.CommunityNewMember";

	public const string ListItemLike = "Microsoft.SharePoint.Microfeed.ListItemLike";

	public const string ListItemRate = "Microsoft.SharePoint.Microfeed.ListItemRate";

	public const string ItemTaggedPost = "Microsoft.SharePoint.Microfeed.ItemTaggedPost";

	public const string BirthdayPost = "Microsoft.SharePoint.Microfeed.BirthdayPost";

	public const string TagFollowingPost = "Microsoft.SharePoint.Microfeed.TagFollowingPost";

	public const string JobTitleChangePost = "Microsoft.SharePoint.Microfeed.JobTitleChangePost";

	public const string WorkplaceAnniversaryPost = "Microsoft.SharePoint.Microfeed.WorkplaceAnniversaryPost";

	public const string AskMeAboutPost = "Microsoft.SharePoint.Microfeed.AskMeAboutPost";

	public const string NoteBoardPost = "Microsoft.SharePoint.Microfeed.NoteBoardPost";

	public const string ContentRatingPost = "Microsoft.SharePoint.Microfeed.ContentRatingPost";

	public const string SiteFollowingPost = "Microsoft.SharePoint.Microfeed.SiteFollowingPost";

	public const string ReferenceTagPost = "Microsoft.SharePoint.Microfeed.ReferenceTagPost";

	public const string InternalReferencePost = "Microsoft.SharePoint.Microfeed.InternalReferencePost";

	public override bool Equals(object obj)
	{
		if (obj == null)
		{
			return false;
		}
		return base.Equals((object)(SPMicrofeedPostDefinitionNames)obj);
	}

	public bool Equals(SPMicrofeedPostDefinitionNames p)
	{
		return base.Equals((object)p);
	}

	public override int GetHashCode()
	{
		return "Microsoft.SharePoint.Microfeed.UserPost".GetHashCode();
	}

	public static bool operator ==(SPMicrofeedPostDefinitionNames a, SPMicrofeedPostDefinitionNames b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		return a == b;
	}

	public static bool operator !=(SPMicrofeedPostDefinitionNames a, SPMicrofeedPostDefinitionNames b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		return !(a != b);
	}
}
