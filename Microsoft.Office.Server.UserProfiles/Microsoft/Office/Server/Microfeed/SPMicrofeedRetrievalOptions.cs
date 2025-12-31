using System;
using System.Collections.Generic;
using Microsoft.Office.Server.FeedCache;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedRetrievalOptions", ServerTypeId = "7D6BF569-E2EF-4AEA-A24E-C56D4412321D", ValueObject = true)]
[Obsolete("Please use SPSocialFeedOptions instead", false)]
public class SPMicrofeedRetrievalOptions
{
	[ClientCallableType(Name = "MicrofeedPublishedFeedType", ServerTypeId = "D4473A37-A650-43FA-A6EB-4AEA105DE408")]
	public enum MicrofeedPublishedFeedType
	{
		Recent,
		Full
	}

	[ClientCallable]
	public MicroBlogType IncludedTypes { get; set; }

	[ClientCallable]
	public bool ContentOnly { get; set; }

	[ClientCallable]
	public bool DropAllSecurityTrimmablePosts { get; set; }

	[ClientCallable]
	public DateTime NewerThan { get; set; }

	[ClientCallable]
	public DateTime OlderThan { get; set; }

	[ClientCallable]
	public int ThreadCount { get; set; }

	[ClientCallable]
	public MicrofeedSortOrder ResultSortOrder { get; set; }

	[ClientCallable]
	public List<string> PostDefinitionFilter { get; set; }

	[ClientCallable]
	public SPMicrofeedContentFormattingOption ContentFormattingOption { get; set; }

	[ClientCallable]
	public bool GatherUnreadMentionCountForUser { get; set; }

	internal MicroBlogEntity CurrentUser { get; set; }

	internal MicroBlogEntity ThreadOwner { get; set; }

	internal Microsoft.Office.Server.Microfeed.MicroBlogItemRepository FeedSource { get; set; }

	internal SPMicrofeedStatusCode FeedSourceExceptionCode
	{
		get
		{
			if ((FeedSource & Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed) != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.None)
			{
				return SPMicrofeedStatusCode.ServerErrorFetchingPublishedFeed;
			}
			if ((FeedSource & Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed) != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.None)
			{
				return SPMicrofeedStatusCode.ServerErrorFetchingConsolidatedFeed;
			}
			if ((FeedSource & Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.CategoricalFeed) != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.None)
			{
				return SPMicrofeedStatusCode.ServerErrorFetchingCategoricalFeed;
			}
			return SPMicrofeedStatusCode.ServerError;
		}
	}

	internal DateTime? newerThanNullable { get; set; }

	internal DateTime? olderThanNullable { get; set; }

	internal MicrofeedPublishedFeedType PubFeedType { get; set; }

	internal bool IsPublicView { get; set; }

	internal SPMicrofeedRetrievalOptions(MicroBlogEntity currentUser, MicroBlogEntity threadOwner)
		: this()
	{
		CurrentUser = currentUser;
		ThreadOwner = threadOwner;
	}

	public SPMicrofeedRetrievalOptions()
	{
		IncludedTypes = MicroBlogType.None;
		OlderThan = DateTime.MinValue;
		ThreadCount = 20;
		PostDefinitionFilter = new List<string>();
		ContentFormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders;
		ResultSortOrder = MicrofeedSortOrder.ModifiedTime;
		IsPublicView = true;
		GatherUnreadMentionCountForUser = false;
		ContentOnly = false;
		DropAllSecurityTrimmablePosts = false;
	}

	internal MicrofeedRetrievalOptions ToClient()
	{
		MicrofeedRetrievalOptions microfeedRetrievalOptions = new MicrofeedRetrievalOptions();
		microfeedRetrievalOptions.ContentFormattingOption = (MicrofeedContentFormattingOptions)ContentFormattingOption;
		microfeedRetrievalOptions.ContentOnly = ContentOnly;
		microfeedRetrievalOptions.DropAllSecurityTrimmablePosts = DropAllSecurityTrimmablePosts;
		microfeedRetrievalOptions.GatherUnreadMentionCountForUser = GatherUnreadMentionCountForUser;
		microfeedRetrievalOptions.IncludedTypes = (Microsoft.SharePoint.Client.Microfeed.MicroBlogType)IncludedTypes;
		microfeedRetrievalOptions.NewerThan = NewerThan;
		microfeedRetrievalOptions.OlderThan = OlderThan;
		microfeedRetrievalOptions.PostDefinitionFilter = PostDefinitionFilter;
		microfeedRetrievalOptions.ResultSortOrder = (Microsoft.SharePoint.Client.Microfeed.MicrofeedSortOrder)ResultSortOrder;
		microfeedRetrievalOptions.ThreadCount = ThreadCount;
		return microfeedRetrievalOptions;
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions FeedCacheRetrievalOptions()
	{
		return new Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions(this);
	}
}
