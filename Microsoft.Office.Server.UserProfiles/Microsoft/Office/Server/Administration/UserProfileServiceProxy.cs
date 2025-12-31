using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.ObjectCache;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("DD3768E9-4204-48c8-AF76-CF0246BE8120")]
[SupportedServiceApplication("E12223EB-F793-4e73-9F5B-3BFCC06ED092", "1.0.0.0", typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy))]
internal sealed class UserProfileServiceProxy : SPIisWebServiceProxy, IServiceProxyAdministration
{
	internal const int CacheContainerDuration = 43200;

	private const string c_UserProfileDataCacheKey = "__UserProfile_DataCache__";

	private const string c_ProfileNotFoundCacheKey = "__UserProfile_ProfileNotFoundCache__";

	[Persisted]
	private List<Guid> m_WebApplicationSyncExcludeList = new List<Guid>();

	[Persisted]
	private int m_ApplicationPropertiesCacheDuration = 5;

	[Persisted]
	private int m_PartitionPropertiesCacheDuration = 1;

	[Persisted]
	private ulong m_PartitionPropertiesCacheSize = 16777215uL;

	[Persisted]
	private int m_DataCacheDuration = 1440;

	[Persisted]
	private ulong m_DataCacheSize = 16777215uL;

	[Persisted]
	private int m_DataCacheObjectDuration = 5;

	[Persisted]
	private ulong m_ProfileNotFoundCacheSize = 1048575uL;

	[Persisted]
	private int m_ProfileNotFoundCacheDuration = 60;

	internal static Microsoft.Office.Server.Administration.UserProfileServiceProxy ServiceProxy => SPFarm.Local.ServiceProxies.GetValue<Microsoft.Office.Server.Administration.UserProfileServiceProxy>(string.Empty);

	internal new Microsoft.Office.Server.Administration.UserProfileApplicationProxyCollection ApplicationProxies => new Microsoft.Office.Server.Administration.UserProfileApplicationProxyCollection(this);

	internal List<Guid> ExcludedWebApplications
	{
		get
		{
			return m_WebApplicationSyncExcludeList;
		}
		set
		{
			m_WebApplicationSyncExcludeList = value;
		}
	}

	public int ApplicationPropertiesCacheDuration
	{
		get
		{
			return m_ApplicationPropertiesCacheDuration;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_ApplicationPropertiesCacheDuration = value;
		}
	}

	public int PartitionPropertiesCacheDuration
	{
		get
		{
			return m_PartitionPropertiesCacheDuration;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_PartitionPropertiesCacheDuration = value;
		}
	}

	public ulong PartitionPropertiesCacheSize
	{
		get
		{
			return m_PartitionPropertiesCacheSize;
		}
		set
		{
			if (value < 65535)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_PartitionPropertiesCacheSize = value;
		}
	}

	public int DataCacheDuration
	{
		get
		{
			return m_DataCacheDuration;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_DataCacheDuration = value;
		}
	}

	public ulong DataCacheSize
	{
		get
		{
			return m_DataCacheSize;
		}
		set
		{
			if (value < 65535)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_DataCacheSize = value;
		}
	}

	public int DataCacheObjectDuration
	{
		get
		{
			return m_DataCacheObjectDuration;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_DataCacheObjectDuration = value;
		}
	}

	public ulong ProfileNotFoundCacheSize
	{
		get
		{
			return m_ProfileNotFoundCacheSize;
		}
		set
		{
			if (value < 65535)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_ProfileNotFoundCacheSize = value;
		}
	}

	public int ProfileNotFoundCacheDuration
	{
		get
		{
			return m_ProfileNotFoundCacheDuration;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_ProfileNotFoundCacheDuration = value;
		}
	}

	public UserProfileServiceProxy()
	{
	}

	internal UserProfileServiceProxy(string name, SPFarm farm)
		: base(farm)
	{
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache GetDataCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID)
	{
		string key = "__UserProfile_DataCache__" + proxy.AppID.ToString();
		if (HttpContext.Current != null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache dataCache = (Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache)HttpContext.Current.Items[key];
			if (dataCache != null)
			{
				if (dataCache.PartitionProperties.PartitionID == partitionID)
				{
					return dataCache;
				}
				ULS.SendTraceTag(5259286u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetDataCache: new DataCache being created for partitionId '{0}'; discarding existing DataCache for partitionId '{1}'..", partitionID, dataCache.PartitionProperties.PartitionID);
			}
		}
		string objectTypeName = typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache).ToString();
		if (!SPCache.Cache.ObjectCacheExists(objectTypeName))
		{
			TimeSpan retentionPeriod = new TimeSpan(0, 43200, 0);
			ulong dataCacheSize = DataCacheSize;
			SPCache.Cache.CreateMossObjectCache(objectTypeName, 1, retentionPeriod, dataCacheSize, expireRecursively: true);
		}
		string text = proxy.Id.ToString() + partitionID.ToString();
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache dataCache2 = SPCache.Cache.Get(objectTypeName, text) as Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache;
		if (dataCache2 == null)
		{
			dataCache2 = new Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache(proxy, partitionID);
			TimeSpan expireAfter = new TimeSpan(0, DataCacheDuration, 0);
			SPCache.Cache.Put(objectTypeName, new SPCachedObject(text, dataCache2, expireAfter));
			ULS.SendTraceTag(6350087u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Added UserProfileApplicationProxy.DataCache for PartitionId {0} DataId {1}", partitionID, text);
		}
		if (HttpContext.Current != null)
		{
			HttpContext.Current.Items[key] = dataCache2;
		}
		return dataCache2;
	}

	internal static void ClearDataCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID)
	{
		string objectTypeName = typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache).ToString();
		string id = proxy.Id.ToString() + partitionID.ToString();
		SPCache.Cache.Delete(objectTypeName, id, recursive: true);
	}

	internal static void ClearDataCache()
	{
		string objectTypeName = typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.DataCache).ToString();
		SPCache.Cache.Clear(objectTypeName);
	}

	internal void AddToProfileNotFoundCache(Guid applicationID, Guid partitionID, string profile)
	{
		string objectTypeName = typeof(Microsoft.Office.Server.Administration.UserProfileServiceProxy).ToString() + "__UserProfile_ProfileNotFoundCache__";
		bool flag = SPCache.Cache.ObjectCacheExists(objectTypeName);
		if (!flag)
		{
			TimeSpan retentionPeriod = new TimeSpan(0, 43200, 0);
			ulong profileNotFoundCacheSize = ProfileNotFoundCacheSize;
			SPCache.Cache.CreateMossObjectCache(objectTypeName, 1, retentionPeriod, profileNotFoundCacheSize, expireRecursively: true);
			flag = SPCache.Cache.ObjectCacheExists(objectTypeName);
		}
		if (flag)
		{
			string id = applicationID.ToString() + partitionID.ToString() + profile;
			TimeSpan expireAfter = new TimeSpan(0, ProfileNotFoundCacheDuration, 0);
			SPCache.Cache.Put(objectTypeName, new SPCachedObject(id, new object(), expireAfter));
		}
	}

	internal static bool CheckProfileNotFoundCache(Guid applicationID, Guid partitionID, string profile)
	{
		string objectTypeName = typeof(Microsoft.Office.Server.Administration.UserProfileServiceProxy).ToString() + "__UserProfile_ProfileNotFoundCache__";
		if (!SPCache.Cache.ObjectCacheExists(objectTypeName))
		{
			return false;
		}
		string id = applicationID.ToString() + partitionID.ToString() + profile;
		object obj = SPCache.Cache.Get(objectTypeName, id);
		return obj != null;
	}

	public Type[] GetProxyTypes()
	{
		return new Type[1] { typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy) };
	}

	public SPPersistedTypeDescription GetProxyTypeDescription(Type serviceApplicationProxyType)
	{
		return new SPPersistedTypeDescription(StringResourceManager.GetString("UserProfileApplicationProxyTypeName"), StringResourceManager.GetString("UserProfileApplicationProxyTypeDescription"));
	}

	public SPServiceApplicationProxy CreateProxy(Type serviceApplicationProxyType, string name, Uri serviceApplicationUri, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplicationProxyType != typeof(Microsoft.Office.Server.Administration.UserProfileApplicationProxy))
		{
			throw new NotSupportedException();
		}
		return new Microsoft.Office.Server.Administration.UserProfileApplicationProxy(name, this, serviceApplicationUri, SPPartitionOptions.UnPartitioned);
	}
}
