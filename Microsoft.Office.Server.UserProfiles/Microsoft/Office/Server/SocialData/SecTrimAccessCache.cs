using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.DistributedCaching;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.DistributedCaching.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

internal sealed class SecTrimAccessCache
{
	internal sealed class SecTrimAccessCacheVelocityWrapper : SPDistributedCache
	{
		internal override Type ClassType => GetType();

		internal SecTrimAccessCacheVelocityWrapper(TimeSpan secTrimAccessCacheTTLHours)
			: base("SecurityTrimSecTrimAccessCache", secTrimAccessCacheTTLHours, SPDistributedCacheContainerType.DistributedSecurityTrimmingCache, encryptData: false)
		{
		}
	}

	private string m_AccountName;

	private string m_CacheKey;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private Guid m_PartitionID = Guid.Empty;

	private Dictionary<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity> m_CacheEntities;

	private SecTrimProviderCallback m_SecTrimProviderCallback;

	private Microsoft.Office.Server.SocialData.SecTrimConfigMgr m_SecTrimConfigMgr;

	private static long s_RetryTicks = 0L;

	private static SecTrimAccessCacheVelocityWrapper s_DataCacheWrapper = null;

	private static readonly SPReaderWriterLock s_dataCachelock = new SPReaderWriterLock("SecurityTrimAccessCacheDataCache", ULSCat.msoulscat_SPS_UserProfiles, 100, LockRecursionPolicy.NoRecursion, 1000);

	private List<Uri> m_CacheMissURIs;

	private DateTime ContainerModifiedUtcTime { get; set; }

	private bool ThrottledState { get; set; }

	private DateTime ThrottledUtcTime { get; set; }

	private Dictionary<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity> CacheEntities => m_CacheEntities;

	internal SecTrimProviderCallback SecTrimProvider => m_SecTrimProviderCallback;

	internal Microsoft.Office.Server.SocialData.SecTrimConfigMgr SecTrimConfigMgr => m_SecTrimConfigMgr;

	internal List<Uri> CacheMissURIs => m_CacheMissURIs;

	internal List<Uri> ApprovedURIs
	{
		get
		{
			return GetApprovedURIs();
		}
		set
		{
			AddTrimmerResults(value);
		}
	}

	private string CacheKey => m_CacheKey;

	private Guid PartitionID => m_PartitionID;

	private bool CachedResults { get; set; }

	private bool NewResults { get; set; }

	private bool UpdatedResults { get; set; }

	private bool CacheOperationFailed { get; set; }

	private bool CacheUpdateRequired
	{
		get
		{
			if (CacheOperationFailed)
			{
				return false;
			}
			if (!NewResults)
			{
				return UpdatedResults;
			}
			return true;
		}
	}

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UPAProxy => m_UPAProxy;

	private string AccountName => m_AccountName;

	private SecTrimAccessCacheVelocityWrapper DataCacheWrapper
	{
		get
		{
			if (s_DataCacheWrapper == null)
			{
				GetDataCacheWrapper(ref s_DataCacheWrapper, s_dataCachelock);
			}
			return s_DataCacheWrapper;
		}
	}

	private void GetDataCacheWrapper(ref SecTrimAccessCacheVelocityWrapper DataCacheWrapper, SPReaderWriterLock dataCachelock)
	{
		bool flag = false;
		using IDisposable disposable = dataCachelock.TryAcquireWriterLock();
		if (DataCacheWrapper == null && disposable != null)
		{
			try
			{
				if (DateTime.UtcNow.Ticks < s_RetryTicks)
				{
					ULS.SendTraceTag(2379916u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.GetDataCacheWrapper - Not trying to create DataCacheWrapper as we tried recently. SPDistributedCache is probably down.");
					flag = true;
				}
				else
				{
					DataCacheWrapper = new SecTrimAccessCacheVelocityWrapper(SecTrimConfigMgr.MaxCacheTTL());
				}
			}
			catch (SPDistributedCacheException ex)
			{
				ULS.SendTraceTag(2379917u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.GetDataCacheWrapper - Encountered exception: {0} while trying to create a SPDistributedCache object. SPDistributedCache is probably down.", ex);
			}
		}
		if (DataCacheWrapper == null)
		{
			if (disposable == null)
			{
				ULS.SendTraceTag(2379918u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.GetDataCacheWrapper - Unable to get the lock to create SPDistributedCache object. Another thread is still trying to create a DataCache and SPDistributedCache is probably down.");
			}
			else
			{
				ULS.SendTraceTag(2379919u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.GetDataCacheWrapper - Unable to create DataCacheWrapper. SPDistributedCache is probably down.");
			}
			if (!flag)
			{
				s_RetryTicks = DateTime.UtcNow.AddMilliseconds(30000.0).Ticks;
			}
			throw new SPDistributedCacheException("SecTrimAccessCache Cache Down");
		}
	}

	internal SecTrimAccessCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid PartitionID, string thisAccountName, string UniqueUserID, string thisKey)
	{
		if (Guid.Empty == PartitionID)
		{
			throw new InvalidOperationException("PartitionID");
		}
		if (string.IsNullOrWhiteSpace(thisAccountName))
		{
			throw new InvalidOperationException("thisAccountName");
		}
		if (string.IsNullOrWhiteSpace(UniqueUserID))
		{
			throw new InvalidOperationException("UniqueUserID");
		}
		m_PartitionID = PartitionID;
		m_AccountName = thisAccountName;
		m_CacheKey = thisKey;
		m_CacheEntities = new Dictionary<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity>();
		m_CacheMissURIs = new List<Uri>();
		m_SecTrimProviderCallback = new SecTrimProviderCallback();
		ContainerModifiedUtcTime = DateTime.UtcNow;
		m_UPAProxy = userProfileApplicationProxy;
		m_SecTrimConfigMgr = new Microsoft.Office.Server.SocialData.SecTrimConfigMgr(userProfileApplicationProxy);
	}

	internal void RegisterSecurityTrimProvider(SecTrimProviderCallback.SecurityTrimProvider securityTrimProvider)
	{
		SecTrimProvider.RegisterSecurityTrimProvider(securityTrimProvider);
	}

	internal List<Uri> InvokeSecurityTrimProviderWithCache(List<Uri> LookupURIs)
	{
		bool flag = false;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FetchUserProfileIsSelf))
		{
			string name = "SecTrimAccessCache.InvokeSecurityTrimProviderWithCache ( Fetching UserProfile.IsSelf )";
			using (new SPMonitoredScope(name))
			{
				flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(new UserProfileManager(m_UPAProxy, m_PartitionID)).IsSelf;
			}
		}
		if (!flag)
		{
			string currentUserName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
			if (!string.Equals(AccountName, currentUserName, StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidOperationException("Invalid Current UserContext");
			}
		}
		if (LookupURIs == null)
		{
			throw new ArgumentNullException("LookupURIs");
		}
		if (LookupURIs.Count == 0)
		{
			return new List<Uri>();
		}
		List<Uri> list = new List<Uri>();
		bool flag2 = SecTrimConfigMgr.CacheEnabled();
		int count = LookupURIs.Count;
		string name2 = "SecTrimAccessCache.InvokeSecurityTrimProviderWithCache.RWCacheAndSecTrimProvider( NumberOfURIsToSecurityTrim:[" + count + "] )";
		using (new SPMonitoredScope(name2))
		{
			try
			{
				bool bWasThrottled = false;
				if (flag2)
				{
					if (QuerySecTrimProvider(LookupURIs))
					{
						using (new SPMonitoredScope("SecTrimAccessCache:InvokeSecurityTrimProviderWithCache.Pluggable.SecTrimProvider"))
						{
							list = SecTrimProvider.CallSecTrimProvider(CacheMissURIs, out bWasThrottled);
							AddTrimmerResults(list, bWasThrottled);
						}
					}
					list = GetApprovedURIs();
					string name3 = "SecTrimAccessCache.InvokeSecurityTrimProviderWithCache.WCache( [ ApprovedURIs:" + list.Count + " ] )";
					using (new SPMonitoredScope(name3))
					{
						WriteBackCacheAndFlush();
					}
				}
				else
				{
					using (new SPMonitoredScope("SecTrimAccessCache:InvokeSecurityTrimProviderWithCache.SecTrimProvider.NoCache.Plug"))
					{
						list = SecTrimProvider.CallSecTrimProvider(LookupURIs, out bWasThrottled);
					}
				}
				if (bWasThrottled)
				{
					ULS.SendTraceTag(2484065u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.InvokeSecurityTrimProviderWithCache: Warning SecTrimProvider isThrottled");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642594u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.InvokeSecurityTrimProviderWithCache: CacheEnabled={0} Unexpected Exception: [{1}]", flag2.ToString(), ex.ToString());
			}
		}
		return list;
	}

	internal void WriteExternallyApprovedUriToCache(Uri ExternallyApprovedUri)
	{
		using (new SPMonitoredScope("SecTrimAccessCache.WriteExternallyApprovedUriToCache"))
		{
			try
			{
				if (null == ExternallyApprovedUri)
				{
					throw new ArgumentNullException("ExternallyApprovedUri");
				}
				if (!SecTrimConfigMgr.CacheEnabled() || !SecTrimConfigMgr.SecTrimOptimizationsEnabled())
				{
					return;
				}
				ReadCacheEntities();
				AddUri(ExternallyApprovedUri, SecTrimAccessCacheData.AccessStateType.Access, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.External);
				using (new SPMonitoredScope("SecTrimAccessCache.WriteExternallyApprovedUriToCache.WriteCacheEntities"))
				{
					WriteBackCacheAndFlush();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2115206u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.WriteExternallyApprovedUriToCache: Unexpected Exception: [{0}]", ex.ToString());
				throw;
			}
		}
	}

	private void ReadCacheEntities(List<Uri> LookUpURIs)
	{
		if (LookUpURIs == null)
		{
			throw new ArgumentNullException("LookUpURIs");
		}
		if (LookUpURIs.Count == 0)
		{
			return;
		}
		try
		{
			ReadCacheEntities();
			MarkCacheEntitiesAsReferenced(LookUpURIs);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1642595u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.ReadCacheEntities: SecTrimAccessCache Read Error Exception: [{0}]", ex.ToString());
		}
	}

	private void ReadCacheEntities()
	{
		using (new SPMonitoredScope("SecTrimAccessCache.ReadCacheEntities: Read From Velocity and manage cache entries"))
		{
			try
			{
				Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection = ReadCache();
				if (secTrimAccessCacheDataCollection != null)
				{
					if (!HasCacheExpired(secTrimAccessCacheDataCollection))
					{
						CachedResults = true;
						ContainerModifiedUtcTime = secTrimAccessCacheDataCollection.ContainerModifiedUtcTime;
						ThrottledUtcTime = secTrimAccessCacheDataCollection.ThrottledUtcTime;
						ThrottledState = secTrimAccessCacheDataCollection.ThrottledState;
						if (DoThrottleProcessing())
						{
							ULS.SendTraceTag(2484066u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCacheEntities: SecTrimProvider is Throttled");
						}
						string name = "SecTrimAccessCache.ReadCacheEntities( [" + secTrimAccessCacheDataCollection.Count + "] )";
						using (new SPMonitoredScope(name))
						{
							foreach (SecTrimAccessCacheData cacheDataItem in secTrimAccessCacheDataCollection.CacheDataItems)
							{
								if (cacheDataItem == null)
								{
									ULS.SendTraceTag(1642625u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCacheEntities: CacheMiss - Key [{0}]", secTrimAccessCacheDataCollection.CacheKey);
									break;
								}
								Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity secTrimAccessCacheEntity = new Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity(SecTrimConfigMgr, cacheDataItem, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.Cache);
								Uri uri = new Uri(secTrimAccessCacheEntity.CacheData.Url);
								CacheEntities.Add(uri, secTrimAccessCacheEntity);
								ULS.SendTraceTag(1642626u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCacheEntities: Read - URI [{0}]", uri.AbsoluteUri);
							}
							return;
						}
					}
					ULS.SendTraceTag(1642624u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCacheEntities: ExpiredTTL - Key [{0}]", secTrimAccessCacheDataCollection.CacheKey);
				}
				else
				{
					ULS.SendTraceTag(1642627u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCacheEntities: SecTrimAccessCache.ReadEntities: Entities returned = 0");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642628u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.ReadSecTrimAccessCacheEntities: SecTrimAccessCache ReadCacheEntities Exception: [{0}]", ex.ToString());
			}
		}
	}

	private void MarkCacheEntitiesAsReferenced(List<Uri> LookUpURIs)
	{
		using (new SPMonitoredScope(" SecTrimAccessCache.MarkCacheEntitiesAsReferenced"))
		{
			try
			{
				if (CacheEntities.Count == 0)
				{
					return;
				}
				foreach (Uri LookUpURI in LookUpURIs)
				{
					Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity value = null;
					if (CacheEntities.TryGetValue(LookUpURI, out value) && value != null)
					{
						ULS.SendTraceTag(1642629u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.MarkCacheEntitiesAsReferenced: Read - URI [{0}]", LookUpURI.AbsoluteUri);
						value.UserReferenced = true;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642630u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.ReadSecTrimAccessCacheEntities: SecTrimAccessCache MarkCacheEntitiesAsReferenced Exception: [{0}]", ex.ToString());
			}
		}
	}

	private bool CacheMiss()
	{
		if (CacheMissURIs.Count <= 0)
		{
			return false;
		}
		return true;
	}

	private void CacheLookup(List<Uri> LookUpURIs)
	{
		if (LookUpURIs == null)
		{
			throw new ArgumentNullException("LookUpURIs");
		}
		if (CacheEntities.Count > 0)
		{
			throw new InvalidOperationException("SecTrimAccessCache.CacheLookup Called with existing data");
		}
		using (new SPMonitoredScope("SecTrimAccessCache.CacheLookup.RCacheAndFilter(Count[" + LookUpURIs.Count + "])"))
		{
			ReadCacheEntities(LookUpURIs);
			m_CacheMissURIs = FilterCacheGetCacheMissURIs(LookUpURIs);
		}
	}

	private bool QuerySecTrimProvider(List<Uri> LookUpURIs)
	{
		CacheLookup(LookUpURIs);
		if (CacheMiss() && !IsThrottled())
		{
			return true;
		}
		return false;
	}

	private List<Uri> FilterCacheGetCacheMissURIs(List<Uri> LookUpURIs)
	{
		List<Uri> list = new List<Uri>();
		List<Uri> list2 = new List<Uri>();
		list2 = (from p in m_CacheEntities.Values
			where !p.HasAccessExpired()
			select p.GetURI()).ToList();
		return LookUpURIs.Except(list2).ToList();
	}

	private List<Uri> GetApprovedURIs()
	{
		List<Uri> list = new List<Uri>();
		return (from p in m_CacheEntities.Values
			where p.AccessState == SecTrimAccessCacheData.AccessStateType.Access && p.UserReferenced
			select p.GetURI()).ToList();
	}

	private TimeSpan GetCacheTTL(DateTime ModifiedTime)
	{
		return ModifiedTime.Subtract(DateTime.UtcNow).Add(SecTrimConfigMgr.MaxCacheTTL());
	}

	internal bool HasCacheExpired(Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection cachDataCollection)
	{
		TimeSpan cacheTTL = GetCacheTTL(cachDataCollection.ContainerModifiedUtcTime);
		return (cacheTTL <= TimeSpan.Zero) ? true : false;
	}

	internal bool DoThrottleProcessing()
	{
		if (!IsThrottled())
		{
			return false;
		}
		TimeSpan timeSpan = ThrottledUtcTime.Subtract(DateTime.UtcNow).Add(SecTrimConfigMgr.ThrottledTTL());
		if (!(timeSpan >= TimeSpan.Zero) && 0 == 0)
		{
			ULS.SendTraceTag(2484067u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.DoThrottleProcessing: SecTrimProvider Throttle time expired");
			SetThrottled(bThrottled: false);
			return false;
		}
		return true;
	}

	internal bool IsThrottled()
	{
		return ThrottledState;
	}

	internal void SetThrottled(bool bThrottled)
	{
		ThrottledState = bThrottled;
		if (ThrottledState)
		{
			ThrottledUtcTime = DateTime.UtcNow;
		}
		ContainerModifiedUtcTime = DateTime.UtcNow;
		UpdatedResults = true;
	}

	private void AddTrimmerResults(List<Uri> approvedURIs)
	{
		AddTrimmerResults(approvedURIs, bWasThrottled: false);
	}

	private void AddTrimmerResults(List<Uri> approvedURIs, bool bWasThrottled)
	{
		List<Uri> list = m_CacheMissURIs.Except(approvedURIs).ToList();
		int count = list.Count;
		int num = Math.Max(0, checked(approvedURIs.Count - list.Count));
		string name = "SecTrimAccessCache.AddTrimmerResults( Approved[" + num + "], Denied[" + count + "] Throttled=" + bWasThrottled.ToString() + ")";
		using (new SPMonitoredScope(name))
		{
			if (!bWasThrottled)
			{
				foreach (Uri item in list)
				{
					AddUri(item, SecTrimAccessCacheData.AccessStateType.Indeterminate, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.SecTrimProvider);
				}
			}
			foreach (Uri approvedURI in approvedURIs)
			{
				AddUri(approvedURI, SecTrimAccessCacheData.AccessStateType.Access, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.SecTrimProvider);
			}
			if (bWasThrottled)
			{
				SetThrottled(bThrottled: true);
			}
		}
	}

	private void AddUri(Uri thisURI, SecTrimAccessCacheData.AccessStateType accessStateType, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType sourceType)
	{
		try
		{
			Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity secTrimAccessCacheEntity = null;
			secTrimAccessCacheEntity = accessStateType switch
			{
				SecTrimAccessCacheData.AccessStateType.Access => CreateApprovedCacheEntity(thisURI, sourceType), 
				SecTrimAccessCacheData.AccessStateType.Indeterminate => CreateDeniedCacheEntity(thisURI), 
				_ => throw new InvalidOperationException("AddUri UnSupported AccessState"), 
			};
			if (secTrimAccessCacheEntity != null)
			{
				AddCacheEntity(secTrimAccessCacheEntity);
				NewResults = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1642632u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.AddUri: Exception: [{0}]", ex.ToString());
		}
	}

	private void AddCacheEntity(Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity secTrimAccessCacheEntity)
	{
		try
		{
			Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity value = null;
			if (CacheEntities.TryGetValue(secTrimAccessCacheEntity.GetURI(), out value))
			{
				if (secTrimAccessCacheEntity.AccessState == SecTrimAccessCacheData.AccessStateType.Access)
				{
					CacheEntities[secTrimAccessCacheEntity.GetURI()] = secTrimAccessCacheEntity;
				}
				else
				{
					UpdateCacheEntity(secTrimAccessCacheEntity);
				}
			}
			else
			{
				CacheEntities.Add(secTrimAccessCacheEntity.GetURI(), secTrimAccessCacheEntity);
			}
			ContainerModifiedUtcTime = DateTime.UtcNow;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1642633u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.AddCacheEntity: Exception: [{0}]", ex.ToString());
		}
	}

	private void WriteBackCacheAndFlush()
	{
		using (new SPMonitoredScope("SecTrimAccessCache.WriteBackCacheAndFlush: Post Access URIs to SecTrimAccessCache"))
		{
			try
			{
				Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection pruneAndSortCacheEntities = GetPruneAndSortCacheEntities();
				if (CacheUpdateRequired)
				{
					WriteCache(pruneAndSortCacheEntities);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642634u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.WriteBackCacheAndFlush: Exception: [{0}]", ex.ToString());
			}
		}
		CacheEntities.Clear();
	}

	private void UpdateCacheEntity(Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity newSecTrimAccessCacheEntity)
	{
		try
		{
			using (new SPMonitoredScope("SecTrimAccessCache.UpdateCacheEntity[" + newSecTrimAccessCacheEntity.CacheData.Url + "]"))
			{
				Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity secTrimAccessCacheEntity = CacheEntities[newSecTrimAccessCacheEntity.GetURI()];
				if (secTrimAccessCacheEntity != null)
				{
					secTrimAccessCacheEntity.DoUpdateExpiredEntity();
					ContainerModifiedUtcTime = DateTime.UtcNow;
					UpdatedResults = true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1642635u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.UpdateCacheEntity: Exception: [{0}]", ex.ToString());
		}
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection GetPruneAndSortCacheEntities()
	{
		using (new SPMonitoredScope("SecTrimAccessCache.GetPruneAndSortCacheEntities: Manage SecTrimAccessCacheDataCollection, Count[" + CacheEntities.Count + "]"))
		{
			try
			{
				if (CacheEntities.Count < SecTrimConfigMgr.MaxNumberOfCacheDataItems())
				{
					return GetSecTrimAccessCacheDataCollection();
				}
				List<KeyValuePair<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity>> list = new List<KeyValuePair<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity>>();
				list = m_CacheEntities.OrderBy((KeyValuePair<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity> p) => p.Value.UserReferenced).ToList();
				int count = Math.Min(list.Count, SecTrimConfigMgr.MaxNumberOfCacheDataItems());
				return GetSecTrimAccessCacheDataCollection(list.GetRange(0, count));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642636u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.GetPruneAndSortCacheEntities: Exception: [{0}]", ex.ToString());
			}
			return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection(CacheKey);
		}
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection GetSecTrimAccessCacheDataCollection()
	{
		Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection = GetSecTrimAccessCacheDataCollection(CacheEntities.ToList());
		secTrimAccessCacheDataCollection.ContainerModifiedUtcTime = ContainerModifiedUtcTime;
		secTrimAccessCacheDataCollection.ThrottledUtcTime = ThrottledUtcTime;
		secTrimAccessCacheDataCollection.ThrottledState = IsThrottled();
		return secTrimAccessCacheDataCollection;
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection GetSecTrimAccessCacheDataCollection(List<KeyValuePair<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity>> cacheResults)
	{
		Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection = new Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection(CacheKey);
		secTrimAccessCacheDataCollection.ContainerModifiedUtcTime = ContainerModifiedUtcTime;
		secTrimAccessCacheDataCollection.ThrottledUtcTime = ThrottledUtcTime;
		secTrimAccessCacheDataCollection.ThrottledState = IsThrottled();
		if (CacheEntities.Count == 0)
		{
			return secTrimAccessCacheDataCollection;
		}
		using (new SPMonitoredScope("SecTrimAccessCache.GetSecTrimAccessCacheDataCollection"))
		{
			try
			{
				foreach (KeyValuePair<Uri, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity> cacheResult in cacheResults)
				{
					try
					{
						Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity value = cacheResult.Value;
						if (value != null)
						{
							secTrimAccessCacheDataCollection.AddCacheDataItem(value.GetCacheData());
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1642637u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.GetSecTrimAccessCacheDataCollection: Exception: [{0}]", ex.ToString());
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1642638u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.GetSecTrimAccessCacheDataCollection: SecTrimAccessCache Exception: [{0}]", ex2.ToString());
			}
		}
		return secTrimAccessCacheDataCollection;
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity CreateApprovedCacheEntity(Uri approvedURI, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType SourceType)
	{
		if (null == approvedURI)
		{
			throw new ArgumentNullException("approvedURI");
		}
		if (!Microsoft.Office.Server.SocialData.SecTrimAccessCacheManager.Helpers.ValidURI(approvedURI))
		{
			ULS.SendTraceTag(1642639u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.CreateApprovedCacheEntity: Invalid URI -[{0}]", approvedURI);
			return null;
		}
		SecTrimAccessCacheData.AccessAuthorityType accessAuthority = SourceType switch
		{
			Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.SecTrimProvider => SecTrimAccessCacheData.AccessAuthorityType.SecTrimProvider, 
			Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.External => SecTrimAccessCacheData.AccessAuthorityType.External, 
			_ => throw new InvalidOperationException("SourceType UnSupported SourceType"), 
		};
		string name = "SecTrimAccessCache.CreateApprovedCacheEntity:( [" + approvedURI.AbsoluteUri + "] )";
		using (new SPMonitoredScope(name))
		{
			try
			{
				SecTrimAccessCacheData secTrimAccessCacheData = new SecTrimAccessCacheData();
				secTrimAccessCacheData.Url = approvedURI.AbsoluteUri;
				secTrimAccessCacheData.AccessAuthority = accessAuthority;
				secTrimAccessCacheData.AccessState = SecTrimAccessCacheData.AccessStateType.Access;
				secTrimAccessCacheData.AccessTTL = SecTrimAccessCacheData.AccessTTLType.Long;
				secTrimAccessCacheData.BackoffCnt = 0;
				secTrimAccessCacheData.LastUpdateTime = DateTime.UtcNow;
				return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity(SecTrimConfigMgr, secTrimAccessCacheData, SourceType);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642640u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.CreateApprovedCacheEntity: SecTrimAccessCache Write Error Exception: [{0}]", ex.ToString());
			}
		}
		return null;
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity CreateDeniedCacheEntity(Uri deniedURI)
	{
		if (null == deniedURI)
		{
			throw new ArgumentNullException("deniedURI");
		}
		if (!Microsoft.Office.Server.SocialData.SecTrimAccessCacheManager.Helpers.ValidURI(deniedURI))
		{
			ULS.SendTraceTag(1642641u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.CreateDeniedCacheEntity: Invalid URI -[{0}]", deniedURI);
			return null;
		}
		string name = "SecTrimAccessCache.CreateDeniedCacheEntity:( [" + deniedURI.AbsoluteUri + "] )";
		using (new SPMonitoredScope(name))
		{
			try
			{
				SecTrimAccessCacheData secTrimAccessCacheData = new SecTrimAccessCacheData();
				secTrimAccessCacheData.Url = deniedURI.AbsoluteUri;
				secTrimAccessCacheData.AccessAuthority = SecTrimAccessCacheData.AccessAuthorityType.SecTrimProvider;
				secTrimAccessCacheData.AccessState = SecTrimAccessCacheData.AccessStateType.Indeterminate;
				secTrimAccessCacheData.AccessTTL = SecTrimAccessCacheData.AccessTTLType.Medium;
				secTrimAccessCacheData.BackoffCnt = 0;
				secTrimAccessCacheData.LastUpdateTime = DateTime.UtcNow;
				return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity(SecTrimConfigMgr, secTrimAccessCacheData, Microsoft.Office.Server.SocialData.SecTrimAccessCacheEntity.SourceType.SecTrimProvider);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1642642u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCache.CreateDeniedCacheEntity: Error Exception: [{0}]", ex.ToString());
			}
		}
		return null;
	}

	private bool WriteCache(Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection, bool bRetryOnFailure = true)
	{
		if (secTrimAccessCacheDataCollection == null)
		{
			throw new ArgumentNullException("secTrimAccessCacheDataCollection");
		}
		TimeSpan cacheTTL = GetCacheTTL(secTrimAccessCacheDataCollection.ContainerModifiedUtcTime);
		if (cacheTTL <= TimeSpan.Zero)
		{
			ULS.SendTraceTag(1642645u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.WriteCache failed as the modified time is beyond our caching window");
			return false;
		}
		bool flag = false;
		string value = Microsoft.Office.Server.SocialData.SecTrimAccessCacheManager.Helpers.ToDcsString(secTrimAccessCacheDataCollection);
		int count = secTrimAccessCacheDataCollection.Count;
		string name = (bRetryOnFailure ? ("SecTrimAccessCache.WriteCache.Retry( NumberOfDataCollectionEntries:[" + count + "] )") : ("SecTrimAccessCache.WriteCache( NumberOfDataCollectionEntries:[" + count + "] )"));
		using (new SPMonitoredScope(name))
		{
			try
			{
				if (DataCacheWrapper.Put(secTrimAccessCacheDataCollection.CacheKey, value, cacheTTL) == null)
				{
					ULS.SendTraceTag(1642646u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SecTrimAccessCache.WriteCache() - Failed Put WriteCacheData");
					return false;
				}
			}
			catch (SPDistributedCacheException ex)
			{
				if (!(ex is SPDistributedCacheConnectionTerminatedException))
				{
					ULS.SendTraceTag(2484097u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.WriteCache Put() - SPDistributedCacheException: {0}", ex);
					throw;
				}
				if (!bRetryOnFailure)
				{
					CacheOperationFailed = true;
					ULS.SendTraceTag(2484096u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.WriteCache Put() - SPDistributedCacheConnectionTerminatedException: {0}", ex);
					throw;
				}
				flag = true;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1642648u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.WriteCache Exception:[{0}]", ex2.ToString());
				throw;
			}
			if (flag)
			{
				ULS.SendTraceTag(2484098u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.WriteCache Put() Error... Retry");
				return WriteCache(secTrimAccessCacheDataCollection, bRetryOnFailure: false);
			}
		}
		return true;
	}

	private Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection ReadCache(bool bRetryOnFailure = true)
	{
		bool flag = false;
		Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection = null;
		string name = (bRetryOnFailure ? "SecTrimAccessCache.ReadCache.Retry)" : "SecTrimAccessCache.ReadCache");
		using (new SPMonitoredScope(name))
		{
			try
			{
				object obj = DataCacheWrapper.GetObject(CacheKey);
				string inputStr = obj as string;
				secTrimAccessCacheDataCollection = Microsoft.Office.Server.SocialData.SecTrimAccessCacheManager.Helpers.FromDcsString(inputStr);
				if (secTrimAccessCacheDataCollection == null)
				{
					ULS.SendTraceTag(1642649u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCache GetObject() No CacheDataCollection Found");
					return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection(CacheKey);
				}
				return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection(CacheKey, secTrimAccessCacheDataCollection);
			}
			catch (SPDistributedCacheException ex)
			{
				if (!(ex is SPDistributedCacheConnectionTerminatedException))
				{
					ULS.SendTraceTag(1642651u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.ReadCache GetObject() - SPDistributedCacheException: {0}", ex);
					throw;
				}
				if (!bRetryOnFailure)
				{
					CacheOperationFailed = true;
					ULS.SendTraceTag(1642650u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.ReadCache GetObject() - SPDistributedCacheConnectionTerminatedException: {0}", ex);
					throw;
				}
				flag = true;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1642652u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SecTrimAccessCache.ReadCache GetObject Exception:[{0}]", ex2.ToString());
				throw;
			}
			if (flag)
			{
				ULS.SendTraceTag(1642653u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCache.ReadCache GetObject() Error... Retry");
				return ReadCache(bRetryOnFailure: false);
			}
		}
		return new Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection(CacheKey);
	}
}
