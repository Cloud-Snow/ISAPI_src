using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.DistributedCaching;

namespace Microsoft.SharePoint.Utilities;

internal class CoauthTransitionTable : AsyncSingleton<CoauthTransitionTable>
{
	private const int s_CacheRefreshRateInSeconds = 5;

	private const string s_regionName = "TransitionIds";

	private static SPReaderWriterLock s_lock = new SPReaderWriterLock("CoauthTransitionTableLock");

	private static SPReaderWriterLock s_UpdateFromCacheLock = new SPReaderWriterLock("CoauthTransitionTableUpdateFromCacheLock", LockRecursionPolicy.NoRecursion, 0, 100);

	private CobaltVelocityCaches.SharedAccessCache m_cache;

	private DateTime m_TimeOfLastCacheQuery;

	private Dictionary<string, object> m_transitionIds;

	public static CoauthTransitionTable Current => AsyncSingleton<CoauthTransitionTable>.Singleton;

	public CoauthTransitionTable()
	{
		m_cache = new CobaltVelocityCaches.SharedAccessCache();
		m_cache.CreateRegion("TransitionIds");
		m_transitionIds = new Dictionary<string, object>();
	}

	public bool AddDocIdToTransitionTable(Guid docId)
	{
		if (IsDocIdInTransitionTable(docId))
		{
			return true;
		}
		int num = 7;
		do
		{
			num--;
			try
			{
				SaveIdToCache(docId);
				ULS.SendTraceTag(6940372u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "CoauthTransitionTable: Doc Id {0} added to table. Total id's in table: {1}", docId, m_transitionIds.Count);
				return true;
			}
			catch (SPDistributedCacheRegionNotFoundException)
			{
				try
				{
					m_cache.CreateRegion("TransitionIds");
				}
				catch (SPDistributedCacheRegionAlreadyExistsException)
				{
				}
				catch (Exception)
				{
					num = 0;
				}
			}
			catch (Exception)
			{
				num = 0;
			}
		}
		while (num > 0);
		ULS.SendTraceTag(6940373u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "CoauthTransitionTable: AddDocIdToTransitionTable Failed.");
		return false;
	}

	public bool RemoveDocIdFromTransitionTable(Guid docId)
	{
		if (!IsDocIdInTransitionTable(docId))
		{
			return true;
		}
		if (RemoveIdFromCache(docId))
		{
			ULS.SendTraceTag(6940374u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "CoauthTransitionTable: Doc Id {0} removed from table. Total id's in table: {1}", docId, m_transitionIds.Count);
			return true;
		}
		ULS.SendTraceTag(6940375u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "CoauthTransitionTable: RemoveDocIdFromTransitionTable Failed.");
		return false;
	}

	public bool IsDocIdInTransitionTable(Guid docId)
	{
		if (m_TimeOfLastCacheQuery.AddSeconds(5.0) < DateTime.UtcNow)
		{
			using IDisposable disposable = s_UpdateFromCacheLock.TryAcquireWriterLock();
			if (disposable != null)
			{
				try
				{
					if (m_TimeOfLastCacheQuery.AddSeconds(5.0) < DateTime.UtcNow)
					{
						IEnumerable<KeyValuePair<string, object>> objectsInRegion = m_cache.GetObjectsInRegion("TransitionIds");
						Dictionary<string, object> transitionIds = objectsInRegion.ToDictionary((KeyValuePair<string, object> pair) => pair.Key, (KeyValuePair<string, object> pair) => pair.Value);
						using (s_lock.AcquireWriterLock())
						{
							m_transitionIds = transitionIds;
							m_TimeOfLastCacheQuery = DateTime.UtcNow;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6940376u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "TransitionTable: GetTableFromCache failed with exception {0}", ex.ToString());
				}
			}
		}
		using (s_lock.AcquireReaderLock())
		{
			return m_transitionIds.ContainsKey(docId.ToString());
		}
	}

	private bool SaveIdToCache(Guid newTransitionId)
	{
		using (s_lock.AcquireWriterLock())
		{
			try
			{
				string key = newTransitionId.ToString();
				m_cache.Put(key, true, "TransitionIds");
				if (!m_transitionIds.ContainsKey(key))
				{
					m_transitionIds.Add(key, true);
				}
				ULS.SendTraceTag(6940377u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "TransitionTable: SaveIdToCache succeeded");
				return true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6940378u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "TransitionTable: SaveIdToCache failed with exception {0}", ex.ToString());
				throw;
			}
		}
	}

	private bool RemoveIdFromCache(Guid deletedId)
	{
		using (s_lock.AcquireWriterLock())
		{
			try
			{
				string key = deletedId.ToString();
				if (m_cache.Remove(key, "TransitionIds"))
				{
					m_transitionIds.Remove(key);
					ULS.SendTraceTag(6940379u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "TransitionTable: RemoveIdFromCache succeeded");
					return true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6940380u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "TransitionTable: RemoveIdFromCache failed with exception {0}", ex.ToString());
			}
			return false;
		}
	}
}
