using System;
using System.Collections.Generic;
using Microsoft.Office.Server.DistributedCaching;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class FeedCacheEntityTagPair
{
	private SPDistributedCacheTagsRegionPair m_distributedCacheTagsRegionPair;

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity Entity { get; set; }

	internal List<string> Tags { get; set; }

	internal Microsoft.Office.Server.FeedCache.LMTEntry LMTEntry { get; set; }

	internal SPDistributedCacheTagsRegionPair SPDistributedCacheTagsRegionPair
	{
		get
		{
			if (m_distributedCacheTagsRegionPair == null)
			{
				if (Entity == null || Tags == null)
				{
					throw new InvalidOperationException();
				}
				m_distributedCacheTagsRegionPair = new SPDistributedCacheTagsRegionPair(Entity.UseUniqueRegion ? Entity.CacheRegionName : Entity.CacheIdentifier, Entity.CacheRegionName, Tags);
			}
			return m_distributedCacheTagsRegionPair;
		}
	}

	internal FeedCacheEntityTagPair(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<string> tags, Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry)
	{
		Entity = entity;
		Tags = tags;
		LMTEntry = lmtEntry;
	}
}
