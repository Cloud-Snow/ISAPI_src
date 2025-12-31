using System;
using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[ServiceBehavior(ConcurrencyMode = ConcurrencyMode.Multiple, InstanceContextMode = InstanceContextMode.Single)]
internal class ProfileDBCacheService : Microsoft.Office.Server.UserProfiles.IProfileDBCacheService
{
	protected delegate List<T> DBCacheFunction<T>(Microsoft.Office.Server.UserProfiles.Cache.IDBCache dbcache, Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria);

	private static List<T> TryCallFunction<T>(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, string tableName, DBCacheFunction<T> cacheFunction)
	{
		bool flag = false;
		try
		{
			if (searchCriteria != null && searchCriteria.CorrelationID != Guid.Empty && searchCriteria.CorrelationID != ULS.CorrelationGet())
			{
				ULS.CorrelationStart(searchCriteria.CorrelationID);
				flag = true;
			}
			if (searchCriteria == null || string.IsNullOrEmpty(searchCriteria.SearchColumn) || searchCriteria.PartitionID == Guid.Empty)
			{
				throw new ArgumentException(null, "searchCriteria");
			}
			Microsoft.Office.Server.UserProfiles.Cache.IDBCache dBCache = Microsoft.Office.Server.UserProfiles.Cache.DBCache.GetDBCache(tableName);
			if (dBCache == null)
			{
				throw new InvalidOperationException("cache creation failed");
			}
			return cacheFunction(dBCache, searchCriteria);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter.FailRequest();
			if (ex is ArgumentException)
			{
				ULS.SendTraceTag(1668183600u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileDBCacheService.{0} Exception: {1}", cacheFunction.Method.Name, ex);
				Microsoft.Office.Server.UserProfiles.Cache.InputFault detail = new Microsoft.Office.Server.UserProfiles.Cache.InputFault(StringResourceManager.GetString("Exception_UserProfile_cs49"));
				throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.InputFault>(detail);
			}
			if (ex is InvalidOperationException)
			{
				ULS.SendTraceTag(1668183601u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileDBCacheService.{0} Exception: {1}", cacheFunction.Method.Name, ex);
				Microsoft.Office.Server.UserProfiles.Cache.ConfigurationFault detail2 = new Microsoft.Office.Server.UserProfiles.Cache.ConfigurationFault(StringResourceManager.GetString("Exception_UserProfile_cs50"));
				throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.ConfigurationFault>(detail2);
			}
			ULS.SendTraceTag(1668183602u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileDBCacheService.{0} Exception: {1}", cacheFunction.Method.Name, ex);
			Microsoft.Office.Server.UserProfiles.Cache.UnknownFault detail3 = new Microsoft.Office.Server.UserProfiles.Cache.UnknownFault(StringResourceManager.GetString("Exception_UserProfile_cs51"));
			throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault>(detail3);
		}
		finally
		{
			if (flag)
			{
				ULS.CorrelationEnd();
			}
		}
	}

	private List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetUserDataInternal(Microsoft.Office.Server.UserProfiles.Cache.IDBCache cache, Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria)
	{
		if (searchCriteria.SearchList == null || searchCriteria.SearchList.Count == 0)
		{
			throw new ArgumentException(null, "searchCriteria");
		}
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> bulk = cache.GetBulk(searchCriteria, searchCriteria.SearchList);
		return bulk.ConvertAll((Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem i) => (Microsoft.Office.Server.UserProfiles.Cache.UserData)i);
	}

	public Microsoft.Office.Server.UserProfiles.Cache.StreamedData<List<Microsoft.Office.Server.UserProfiles.Cache.UserData>> GetUserData(Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria)
	{
		List<Microsoft.Office.Server.UserProfiles.Cache.UserData> data;
		using (new SPMonitoredScope("ProfileDBCacheService.GetUserData"))
		{
			data = TryCallFunction(searchCriteria, "UserProfile_Full", GetUserDataInternal);
		}
		return new Microsoft.Office.Server.UserProfiles.Cache.StreamedData<List<Microsoft.Office.Server.UserProfiles.Cache.UserData>>(data);
	}
}
