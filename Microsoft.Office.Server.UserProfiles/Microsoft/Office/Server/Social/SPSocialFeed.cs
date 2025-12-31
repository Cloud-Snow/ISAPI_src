using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeed", ServerTypeId = "0EB7D3EA-3238-4CAA-9D34-7AD86514B18B", ValueObject = true)]
public class SPSocialFeed : Microsoft.Office.Server.Social.ISocialOperationResult
{
	[ClientCallableProperty(SetProperty = false)]
	public SPSocialThread[] Threads { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int UnreadMentionCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime OldestProcessed { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime NewestProcessed { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialFeedAttributes Attributes { get; internal set; }

	internal bool IsWritableByCurrentUser { get; private set; }

	internal SPSocialFeed()
	{
	}

	internal SPSocialFeed(SPMicrofeedThreadCollection mfFeed, bool createReferenceTargetDigests)
	{
		Func<SPMicrofeedThread, SPSocialThread> converter = (SPMicrofeedThread mfThread) => SPSocialThread.Create(mfThread, createReferenceTargetDigests);
		Threads = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(mfFeed, converter);
		if (mfFeed != null)
		{
			UnreadMentionCount = mfFeed.CurrentUserUnreadMentionCount;
			IsWritableByCurrentUser = mfFeed.CanCurrentUserAddToThreadOwner;
			OldestProcessed = mfFeed.OldestProcessed;
			NewestProcessed = mfFeed.NewestProcessed;
		}
		Attributes = SPSocialFeedAttributes.MoreThreadsAvailable;
		if (Microsoft.Office.Server.Social.YammerSwitch.IsEnabled)
		{
			Attributes |= SPSocialFeedAttributes.MovedToYammer;
		}
		if (IsValidTimestamp(OldestProcessed) && IsValidTimestamp(NewestProcessed))
		{
			Attributes |= SPSocialFeedAttributes.ValidTimeRange;
		}
	}

	internal static SPSocialFeed FromClient(SocialFeed feed)
	{
		if (feed != null)
		{
			SPSocialFeed sPSocialFeed = new SPSocialFeed();
			sPSocialFeed.Threads = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(feed.Threads, SPSocialThread.FromClient);
			sPSocialFeed.UnreadMentionCount = feed.UnreadMentionCount;
			sPSocialFeed.OldestProcessed = feed.OldestProcessed;
			sPSocialFeed.NewestProcessed = feed.NewestProcessed;
			sPSocialFeed.Attributes = (SPSocialFeedAttributes)feed.Attributes;
			return sPSocialFeed;
		}
		return null;
	}

	internal void ProcessCrossDomainImages()
	{
		if (Threads != null)
		{
			Array.ForEach(Threads, delegate(SPSocialThread thread)
			{
				thread.ProcessCrossDomainImages();
			});
		}
	}

	private static bool IsValidTimestamp(DateTime timestamp)
	{
		if (timestamp != DateTime.MinValue)
		{
			return timestamp != DateTime.MaxValue;
		}
		return false;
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
