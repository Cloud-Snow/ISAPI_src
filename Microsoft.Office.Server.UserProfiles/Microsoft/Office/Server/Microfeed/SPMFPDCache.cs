using System;
using System.Collections.Concurrent;
using System.Globalization;
using Microsoft.Office.Server.ObjectCache;

namespace Microsoft.Office.Server.Microfeed;

internal sealed class SPMFPDCache
{
	private const int CacheContainerDuration = 4800;

	private const ulong CacheSize = 1048575uL;

	private const string cacheType = "SPMFPDCache.Singleton";

	private static volatile Microsoft.Office.Server.Microfeed.SPMFPDCache s_SPMFPDCache = null;

	private static object s_syncRoot = new object();

	private TimeSpan m_RetentionPeriod = new TimeSpan(0, 4800, 0);

	private ConcurrentDictionary<string, string> m_DefinitionIdToNameMapping;

	internal static Microsoft.Office.Server.Microfeed.SPMFPDCache Cache
	{
		get
		{
			if (s_SPMFPDCache == null)
			{
				lock (s_syncRoot)
				{
					if (s_SPMFPDCache == null)
					{
						s_SPMFPDCache = new Microsoft.Office.Server.Microfeed.SPMFPDCache();
					}
				}
			}
			return s_SPMFPDCache;
		}
	}

	private SPMFPDCache()
	{
		if (!SPCache.Cache.ObjectCacheExists("SPMFPDCache.Singleton"))
		{
			TimeSpan retentionPeriod = new TimeSpan(0, 4800, 0);
			ulong maxBytes = 1048575uL;
			SPCache.Cache.CreateMossObjectCache("SPMFPDCache.Singleton", 1, retentionPeriod, maxBytes);
			m_DefinitionIdToNameMapping = new ConcurrentDictionary<string, string>();
		}
	}

	internal SPMFPDefinition GetMicrofeedPostDefinition(Guid partitionId, string definitionName)
	{
		string id = CreateCacheId(partitionId, definitionName);
		SPMFPDefinition sPMFPDefinition = SPCache.Cache.Get("SPMFPDCache.Singleton", id) as SPMFPDefinition;
		if (sPMFPDefinition == null)
		{
			sPMFPDefinition = SPCache.Cache.Get("SPMFPDCache.Singleton", id) as SPMFPDefinition;
		}
		return sPMFPDefinition;
	}

	internal SPMFPDefinition GetMicrofeedPostDefinition(Guid partitionId, long definitionId)
	{
		string key = CreateMappingId(partitionId, definitionId);
		string value = null;
		if (m_DefinitionIdToNameMapping.TryGetValue(key, out value))
		{
			return GetMicrofeedPostDefinition(partitionId, value);
		}
		return null;
	}

	internal void PutMicrofeedPostDefinition(SPMFPDefinition postDefinition)
	{
		string id = CreateCacheId(postDefinition.PartitionId, postDefinition.DefinitionName);
		SPMFPDefinition sPMFPDefinition = SPCache.Cache.Get("SPMFPDCache.Singleton", id) as SPMFPDefinition;
		if (sPMFPDefinition == null)
		{
			SPCache.Cache.Put("SPMFPDCache.Singleton", new SPCachedObject(id, postDefinition, m_RetentionPeriod));
		}
		string key = CreateMappingId(postDefinition.PartitionId, postDefinition.DefinitionId);
		if (!m_DefinitionIdToNameMapping.ContainsKey(key))
		{
			m_DefinitionIdToNameMapping.AddOrUpdate(key, postDefinition.DefinitionName, (string k, string oldValue) => postDefinition.DefinitionName);
		}
	}

	internal void UpdateMicrofeedPostDefinition(SPMFPDefinition postDefinition)
	{
		string id = CreateCacheId(postDefinition.PartitionId, postDefinition.DefinitionName);
		if (SPCache.Cache.Get("SPMFPDCache.Singleton", id) is SPMFPDefinition)
		{
			SPCache.Cache.Delete("SPMFPDCache.Singleton", id);
			SPCache.Cache.Put("SPMFPDCache.Singleton", new SPCachedObject(id, postDefinition, m_RetentionPeriod));
		}
	}

	internal void DeleteMicrofeedPostDefinition(SPMFPDefinition postDefinition)
	{
		string id = CreateCacheId(postDefinition.PartitionId, postDefinition.DefinitionName);
		if (SPCache.Cache.Get("SPMFPDCache.Singleton", id) is SPMFPDefinition)
		{
			SPCache.Cache.Delete("SPMFPDCache.Singleton", id);
		}
	}

	private string CreateCacheId(Guid partionId, string definitionName)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
		{
			partionId.ToString("N"),
			definitionName
		});
	}

	private string CreateMappingId(Guid partionId, long definitionId)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
		{
			partionId.ToString("N"),
			definitionId
		});
	}
}
