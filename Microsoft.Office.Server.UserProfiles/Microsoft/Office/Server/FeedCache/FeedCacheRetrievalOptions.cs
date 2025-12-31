using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "FCRO", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal class FeedCacheRetrievalOptions : IExtensibleDataObject
{
	[DataMember(Name = "a", EmitDefaultValue = false)]
	internal List<int> DefinitionIds;

	[DataMember(Name = "g", EmitDefaultValue = false)]
	internal DateTime? NewerThan;

	[DataMember(Name = "h", EmitDefaultValue = false)]
	internal DateTime? OlderThan;

	[DataMember(Name = "i", EmitDefaultValue = false)]
	internal TimeSpan Timeout;

	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember(Name = "b", EmitDefaultValue = false)]
	internal int IncludedTypes { get; set; }

	[DataMember(Name = "c", EmitDefaultValue = false)]
	internal bool DropTrimmablePosts { get; set; }

	[DataMember(Name = "d", EmitDefaultValue = false)]
	internal int MaxItemsPerEntity { get; set; }

	[DataMember(Name = "e", EmitDefaultValue = false)]
	internal int MaxNumberEntities { get; set; }

	[DataMember(Name = "f", EmitDefaultValue = false)]
	internal int MaxTotalItems { get; set; }

	private void AddDefinitionId(SPMFPDefinition definition)
	{
		if (definition != null)
		{
			if (DefinitionIds == null)
			{
				DefinitionIds = new List<int>();
			}
			DefinitionIds.Add(checked((int)definition.DefinitionId));
		}
	}

	internal FeedCacheRetrievalOptions(SPMicrofeedRetrievalOptions retOptions)
	{
		if (retOptions == null)
		{
			throw new ArgumentNullException("retOptions");
		}
		if (retOptions.CurrentUser == null)
		{
			throw new ArgumentNullException("retOptions.CurrentUser");
		}
		if (retOptions.PostDefinitionFilter != null)
		{
			SPMFPDManager postDefinitionManager = retOptions.CurrentUser.PostDefinitionManager;
			if (postDefinitionManager != null)
			{
				foreach (string item in retOptions.PostDefinitionFilter)
				{
					AddDefinitionId(postDefinitionManager.GetMicrofeedPostDefinition(item));
				}
			}
		}
		IncludedTypes = (int)retOptions.IncludedTypes;
		if (Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifySocialTrimmingAccess())
		{
			DropTrimmablePosts = retOptions.DropAllSecurityTrimmablePosts;
		}
		else
		{
			DropTrimmablePosts = true;
		}
		NewerThan = retOptions.newerThanNullable;
		OlderThan = retOptions.olderThanNullable;
		Timeout = Microsoft.Office.Server.Microfeed.MicroBlogLimits.CacheLookupTimeout;
		MaxItemsPerEntity = Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxCacheItemsPerEntity;
		MaxNumberEntities = 60;
		MaxTotalItems = retOptions.ThreadCount;
		if (retOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.CategoricalFeed && retOptions.ThreadCount < MaxItemsPerEntity)
		{
			MaxItemsPerEntity = retOptions.ThreadCount;
		}
	}

	internal FeedCacheRetrievalOptions()
	{
		IncludedTypes = 510;
	}
}
