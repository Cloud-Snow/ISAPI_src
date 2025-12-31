using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeedOptions", ServerTypeId = "86CFC806-C9BB-448A-AED2-C7FF9A5B7EE6", ValueObject = true)]
public class SPSocialFeedOptions
{
	[ClientCallableProperty]
	public DateTime NewerThan { get; set; }

	[ClientCallableProperty]
	public DateTime OlderThan { get; set; }

	[ClientCallableProperty]
	public int MaxThreadCount { get; set; }

	[ClientCallableProperty]
	public SPSocialFeedSortOrder SortOrder { get; set; }

	internal SPMicrofeedRetrievalOptions ToMicrofeedRetrievalOptions()
	{
		SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = new SPMicrofeedRetrievalOptions();
		sPMicrofeedRetrievalOptions.NewerThan = NewerThan;
		sPMicrofeedRetrievalOptions.OlderThan = OlderThan;
		sPMicrofeedRetrievalOptions.ThreadCount = MaxThreadCount;
		sPMicrofeedRetrievalOptions.ResultSortOrder = ((SortOrder == SPSocialFeedSortOrder.ByCreatedTime) ? MicrofeedSortOrder.CreatedTime : MicrofeedSortOrder.ModifiedTime);
		return sPMicrofeedRetrievalOptions;
	}

	internal static SocialFeedOptions ToClient(SPSocialFeedOptions options)
	{
		if (options != null)
		{
			SocialFeedOptions socialFeedOptions = new SocialFeedOptions();
			socialFeedOptions.NewerThan = options.NewerThan;
			socialFeedOptions.OlderThan = options.OlderThan;
			socialFeedOptions.MaxThreadCount = options.MaxThreadCount;
			socialFeedOptions.SortOrder = (SocialFeedSortOrder)options.SortOrder;
			return socialFeedOptions;
		}
		return null;
	}
}
