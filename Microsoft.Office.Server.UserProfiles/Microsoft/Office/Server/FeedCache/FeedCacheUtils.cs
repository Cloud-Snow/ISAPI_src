using System;
using System.Collections.Generic;
using System.Security.Cryptography;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.FeedCache;

internal static class FeedCacheUtils
{
	internal static bool IsSupportedRemoteFarm(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		Version version = new Version(upaProxy.ProfileDatabaseSchemaVersion);
		return version >= Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.MinSupportedRemoteFarmVersion;
	}

	internal static string ComputeSecureHash(DateTime timeStamp, Guid upaSecret)
	{
		long value = timeStamp.ToBinary();
		byte[] array = upaSecret.ToByteArray();
		int num = checked(8 + array.Length);
		byte[] array2 = new byte[num];
		Buffer.BlockCopy(BitConverter.GetBytes(value), 0, array2, 0, 8);
		Buffer.BlockCopy(array, 0, array2, 8, array.Length);
		using SHA256 sHA = new SHA256Managed();
		byte[] inArray = sHA.ComputeHash(array2);
		return Convert.ToBase64String(inArray);
	}

	internal static bool ValidateSecureHash(DateTime timeStamp, string secureHash, Guid upaSecret)
	{
		if (timeStamp > DateTime.UtcNow.AddMinutes(5.0) || timeStamp < DateTime.UtcNow.AddMinutes(-5.0))
		{
			return false;
		}
		if (SPUtility.CryptSafeEquals(secureHash, ComputeSecureHash(timeStamp, upaSecret)))
		{
			return true;
		}
		return false;
	}

	internal static void SendRepopulationRequest(string siteUrl, Microsoft.Office.Server.FeedCache.FeedCacheImplementation feedCache)
	{
		using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(new Uri(siteUrl), appOnly: true);
		if (!sPS2SAppExecutionContext.IsLocal)
		{
			ClientContext clientContext = sPS2SAppExecutionContext.ClientContext;
			MicrofeedManager microfeedManager = new MicrofeedManager(clientContext);
			clientContext.Load(microfeedManager);
			clientContext.ExecuteQuery();
			DateTime utcNow = DateTime.UtcNow;
			ClientResult<MicrofeedStatusCode> clientResult = microfeedManager.RepopulateLMT(utcNow, feedCache.ComputeSecureHash(utcNow));
			clientContext.ExecuteQuery();
			ULS.SendTraceTag(1671746u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "mbm.RepopulateLMT call returned {0}", clientResult);
		}
	}

	internal static List<Microsoft.Office.Server.FeedCache.LMTEntry> GetLMTEntryList(Dictionary<string, object> lastModifiedTimesDictionary, out List<string> missingLMTEntries)
	{
		List<Microsoft.Office.Server.FeedCache.LMTEntry> list = new List<Microsoft.Office.Server.FeedCache.LMTEntry>();
		missingLMTEntries = new List<string>();
		foreach (KeyValuePair<string, object> item in lastModifiedTimesDictionary)
		{
			ULS.PerfmonIncrement(PCID.LMTCacheMissRatio_RawBase, list.Count);
			Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(item.Value);
			if (lMTEntry == null)
			{
				ULS.PerfmonIncrement(PCID.LMTCacheMiss_Ratio, 1L);
				missingLMTEntries.Add(item.Key);
			}
			else
			{
				lMTEntry.AssociatedFeedCacheEntityIdentifier = item.Key;
				list.Add(lMTEntry);
			}
		}
		return list;
	}

	internal static Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntity> GetEntityDictionary(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> entityList)
	{
		Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntity> dictionary = new Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity entity in entityList)
		{
			if (!dictionary.TryGetValue(entity.CacheIdentifier, out var _))
			{
				dictionary.Add(entity.CacheIdentifier, entity);
			}
		}
		return dictionary;
	}

	internal static Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> GetEntityAndTimeDictionary(List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityTimePairList, out List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> entityList)
	{
		Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> dictionary = new Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
		entityList = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair entityTimePair in entityTimePairList)
		{
			if (!dictionary.ContainsKey(entityTimePair.Entity.CacheIdentifier))
			{
				dictionary.Add(entityTimePair.Entity.CacheIdentifier, entityTimePair);
				entityList.Add(entityTimePair.Entity);
			}
		}
		return dictionary;
	}
}
