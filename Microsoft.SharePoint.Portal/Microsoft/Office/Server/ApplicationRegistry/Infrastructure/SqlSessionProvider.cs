using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.ApplicationRegistry.SharedService;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Topology;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Represents the SQL session provider to connect to the Shared Services Provider database.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SqlSessionProvider
{
	private static SqlSessionProvider instance;

	private static object syncRoot = new object();

	private ApplicationRegistryServiceApplicationProxy staticProxy;

	[ThreadStatic]
	private static ApplicationRegistryServiceApplicationProxy threadLocalProxy;

	private SqlSessionProvider()
	{
	}

	/// <summary>Returns the singleton SQL session provider to connect to the Shared Services Provider database.</summary>
	/// <returns>The singleton instance of the SQLSessionProvider.</returns>
	public static SqlSessionProvider Instance()
	{
		if (instance == null)
		{
			lock (syncRoot)
			{
				if (instance == null)
				{
					instance = new SqlSessionProvider();
					if (SPServiceContext.Current != null)
					{
						ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy = SPServiceContext.Current.GetDefaultProxy(typeof(ApplicationRegistryServiceApplicationProxy)) as ApplicationRegistryServiceApplicationProxy;
						if (applicationRegistryServiceApplicationProxy != null)
						{
							CacheInvalidationStateTracker.Instance.ApplicationProxy = applicationRegistryServiceApplicationProxy;
						}
					}
				}
			}
		}
		return instance;
	}

	/// <summary>Sets the Shared Services Provider to use in the object model with the Shared Services Provider for the specified server context.</summary>
	/// <param name="serverContext">A ServerContext object.</param>
	[Obsolete("ServerContext is obsolete. Use SetSharedResourceProviderToUse(SPServiceContext).", false)]
	public void SetSharedResourceProviderToUse(ServerContext serverContext)
	{
		if (serverContext == null)
		{
			throw new ArgumentNullException("serverContext");
		}
		SetSharedResourceProviderToUse(serverContext.ServiceContext);
	}

	public void SetSharedResourceProviderToUse(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (SPServiceContext.Current == null)
		{
			staticProxy = serviceContext.GetDefaultProxy(typeof(ApplicationRegistryServiceApplicationProxy)) as ApplicationRegistryServiceApplicationProxy;
			CacheInvalidationStateTracker.Instance.ApplicationProxy = staticProxy;
			AbstractMaterializer.DistributedCacheInvalidate();
			return;
		}
		throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SqlSessionProvider_CannotOverrideServerContext));
	}

	public void ResetThreadLocalSharedResourceProviderToUse()
	{
		threadLocalProxy = null;
	}

	public void SetThreadLocalSharedResourceProviderToUse(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (SPServiceContext.Current == null)
		{
			threadLocalProxy = serviceContext.GetDefaultProxy(typeof(ApplicationRegistryServiceApplicationProxy)) as ApplicationRegistryServiceApplicationProxy;
			return;
		}
		throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SqlSessionProvider_CannotOverrideServerContext));
	}

	public void SetThreadLocalApplicationProxyToUse(ApplicationRegistryServiceApplicationProxy proxy)
	{
		if (proxy == null)
		{
			throw new ArgumentNullException("proxy");
		}
		threadLocalProxy = proxy;
	}

	public void SetStaticApplicationProxyToUse(ApplicationRegistryServiceApplicationProxy proxy)
	{
		if (proxy == null)
		{
			throw new ArgumentNullException("proxy");
		}
		if (SPServiceContext.Current == null)
		{
			staticProxy = proxy;
			CacheInvalidationStateTracker.Instance.ApplicationProxy = staticProxy;
			AbstractMaterializer.DistributedCacheInvalidate();
			return;
		}
		throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SqlSessionProvider_CannotOverrideServerContext));
	}

	/// <summary>Sets the Shared Resource Provider to use in the object model.</summary>
	/// <param name="sharedResourceProviderName">The Shared Services Provider name to use. For example, SharedServices1.</param>
	public void SetSharedResourceProviderToUse(string sharedResourceProviderName)
	{
		if (string.IsNullOrEmpty(sharedResourceProviderName))
		{
			throw new ArgumentNullException("sharedResourceProviderName");
		}
		if (SPServiceContext.Current == null)
		{
			if (SPFarm.Local == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_ServerFarmLocalNull));
			}
			foreach (SPServiceApplicationProxyGroup serviceApplicationProxyGroup in SPFarm.Local.ServiceApplicationProxyGroups)
			{
				foreach (SPServiceApplicationProxy proxy in serviceApplicationProxyGroup.Proxies)
				{
					ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy = proxy as ApplicationRegistryServiceApplicationProxy;
					if (applicationRegistryServiceApplicationProxy != null && proxy.Name == sharedResourceProviderName)
					{
						staticProxy = applicationRegistryServiceApplicationProxy;
						break;
					}
				}
			}
			if (staticProxy == null)
			{
				foreach (SPServiceApplicationProxyGroup serviceApplicationProxyGroup2 in SPFarm.Local.ServiceApplicationProxyGroups)
				{
					foreach (SPServiceApplicationProxy proxy2 in serviceApplicationProxyGroup2.Proxies)
					{
						ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy2 = proxy2 as ApplicationRegistryServiceApplicationProxy;
						if (applicationRegistryServiceApplicationProxy2 != null && proxy2.Name == sharedResourceProviderName)
						{
							staticProxy = applicationRegistryServiceApplicationProxy2;
							break;
						}
					}
				}
				if (staticProxy == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SqlSessionProvider_cs0), new object[1] { sharedResourceProviderName }));
				}
			}
			CacheInvalidationStateTracker.Instance.ApplicationProxy = staticProxy;
			AbstractMaterializer.DistributedCacheInvalidate();
			return;
		}
		throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SqlSessionProvider_CannotOverrideServerContext));
	}

	internal SqlSession GetSqlSession()
	{
		if (AbstractMaterializer.dbConnString == null)
		{
			return GetCurrentProxy().SqlSession;
		}
		SqlConnectionString sqlConnectionString = new SqlConnectionString(AbstractMaterializer.dbConnString);
		return new SqlSession(sqlConnectionString);
	}

	internal ApplicationRegistryServiceApplicationProxy GetCurrentProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current != null)
		{
			ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy = current.GetDefaultProxy(typeof(ApplicationRegistryServiceApplicationProxy)) as ApplicationRegistryServiceApplicationProxy;
			if (applicationRegistryServiceApplicationProxy == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
			}
			return applicationRegistryServiceApplicationProxy;
		}
		if (threadLocalProxy != null)
		{
			return threadLocalProxy;
		}
		if (staticProxy != null)
		{
			return staticProxy;
		}
		throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SqlSessionProvider_NoServerContext));
	}

	internal ApplicationRegistryServiceApplicationProxy TryGetCurrentProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current != null)
		{
			return current.GetDefaultProxy(typeof(ApplicationRegistryServiceApplicationProxy)) as ApplicationRegistryServiceApplicationProxy;
		}
		if (threadLocalProxy != null)
		{
			return threadLocalProxy;
		}
		if (staticProxy != null)
		{
			return staticProxy;
		}
		return null;
	}
}
