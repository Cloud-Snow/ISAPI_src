using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Security.Permissions;
using System.Threading;
using Microsoft.ApplicationServer.Caching;
using Microsoft.ApplicationServer.Caching.AdminApi;
using Microsoft.ApplicationServer.Caching.Commands;
using Microsoft.ApplicationServer.Caching.Configuration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.SharePoint.DistributedCaching.Utilities;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal class SPVelocityPowerShellWrapper
{
	private delegate void CodeToRunWithRetries();

	private static bool s_IsPipeLineInitialized;

	private static string DistributedCacheModulePath
	{
		get
		{
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\AppFabric\\V1.0\\");
					if (registryKey == null)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "AppFabric caching components is not installed"));
					}
					string text = registryKey.GetValue("InstallPath").ToString();
					text += "PowershellModules\\";
					ULS.SendTraceTag(1442080u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheModulePath '{0}'", text);
					return text;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1442081u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while reading DistributedCacheModulePath, exception '{0}'", ex.ToString());
				throw;
			}
		}
	}

	private static Runspace CreatePSRunSpace()
	{
		try
		{
			InitialSessionState initialSessionState = InitialSessionState.CreateDefault();
			string text = DistributedCacheModulePath + "DistributedCacheAdministration";
			string text2 = DistributedCacheModulePath + "DistributedCacheConfiguration";
			initialSessionState.ImportPSModule(new string[2] { text, text2 });
			initialSessionState.ThrowOnRunspaceOpenError = true;
			Runspace runspace = RunspaceFactory.CreateRunspace(initialSessionState);
			runspace.Open();
			ULS.SendTraceTag(83341u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully imported DistributedCacheAdministration & DistributedCacheConfiguration modules.");
			return runspace;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83342u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while importing DistributedCacheAdministration & DistributedCacheConfiguration modules. Exception: '{0}'.", ex.ToString());
			throw;
		}
	}

	private static Pipeline GetPipeLine(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83343u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetPipeLine with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			Runspace runspace = CreatePSRunSpace();
			Pipeline pipeline = runspace.CreatePipeline();
			if (!s_IsPipeLineInitialized)
			{
				Command command = new Command("Use-CacheCluster");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				pipeline.Commands.Add(command);
				s_IsPipeLineInitialized = true;
			}
			ULS.SendTraceTag(83344u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetPipeLine with parameters provider: '{0}' , connectionString: '{1}'", provider, connectionString);
			return pipeline;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83345u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetPipeLine with paramaters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	private static Collection<ClusterInfo> GetCacheClusterInfo(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83346u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheClusterInfo with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheClusterInfo");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<ClusterInfo> result = ConvertResultsHelper<ClusterInfo>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(83347u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheClusterInfo with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83348u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetCacheClusterInfo with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static bool IsCacheClusterIntialized(string provider, string connectionString)
	{
		try
		{
			Collection<ClusterInfo> cacheClusterInfo = GetCacheClusterInfo(provider, connectionString);
			if (cacheClusterInfo != null && cacheClusterInfo.Count > 0)
			{
				return cacheClusterInfo[0].IsInitialized;
			}
			ULS.SendTraceTag(528737u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Cache Cluster is not intialized yet.");
			return false;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83349u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing IsCacheClusterIntialized with parameters provider: '{0}' , and connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void CreateNewCacheCluster(string provider, string connectionString, string size)
	{
		try
		{
			ULS.SendTraceTag(83350u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling CreateNewCacheCluster with parameters provider: '{0}' , connectionString: '{1}' , Size: '{2}'", provider, connectionString, size);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("New-CacheCluster");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("Size", size);
				command.Parameters.Add("Offloading", "true");
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83351u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed CreateNewCacheCluster with parameters provider: '{0}' , connectionString: '{1}' , Size: '{2}'.", provider, connectionString, size);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83352u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing CreateNewCacheCluster with parameters provider: '{0}' , connectionString: '{1}', Size: '{2}'. Exception: '{3}'. ", provider, connectionString, size, ex.ToString());
			throw;
		}
	}

	internal static void RemoveCacheCluster(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83353u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RemoveCacheCluster with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Remove-CacheCluster");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("Force");
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83354u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed RemoveCacheCluster with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83355u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing RemoveCacheCluster with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void UseCacheCluster(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83356u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling UseCacheCluster with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			using (CreatePSRunSpace())
			{
				using Pipeline pipeline = GetPipeLine(provider, connectionString);
				Command command = new Command("Use-CacheCluster");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83357u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed with parameters provider '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83358u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing UseCacheCluster with parameters provider '{0}' , connectionString '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void RegisterCacheHost(string provider, string connectionString, string serviceAccount, int cachePort, int clusterPort, int arbitrationPort, int replicationPort, string hostName, uint cacheSizeInMB)
	{
		try
		{
			ULS.SendTraceTag(83359u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RegisterCacheHost with parameters provider: '{0}' , connectionString: '{1}' , serviceAccount: '{2}',\r\n                                cachePort: '{3}' , clusterPort: '{4}' , arbitrationPort: '{5}' , replicationPort: '{6}', hostName: '{7}'.", provider, connectionString, serviceAccount, cachePort, clusterPort, arbitrationPort, replicationPort, hostName);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Register-CacheHost");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("Account", serviceAccount);
				command.Parameters.Add("CachePort", cachePort);
				command.Parameters.Add("ClusterPort", clusterPort);
				command.Parameters.Add("ArbitrationPort", arbitrationPort);
				command.Parameters.Add("ReplicationPort", replicationPort);
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CacheSize", (int)cacheSizeInMB);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83360u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed  RegisterCacheHost with parameters provider: '{0}' ,connectionString: '{1}' , serviceAccount: '{2}' ,\r\n                                cachePort: '{3}' , clusterPort: '{4}' , arbitrationPort: '{5}' , replicationPort: '{6}' , hostName: '{7}'.", provider, connectionString, serviceAccount, cachePort, clusterPort, arbitrationPort, replicationPort, hostName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83361u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing RegisterCacheHost with parameters provider: '{0}' ,connectionString: '{1}' , serviceAccount: '{2}' ,\r\n                                cachePort: '{3}' , clusterPort: '{4}' , arbitrationPort: '{5}' , replicationPort: '{6}' , hostName: '{7}'. Exception: '{8}'.", provider, connectionString, serviceAccount, cachePort, clusterPort, arbitrationPort, replicationPort, hostName, ex.ToString());
			throw;
		}
	}

	internal static void AddCacheHost(string provider, string connectionString, string serviceAccount)
	{
		try
		{
			ULS.SendTraceTag(83362u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling AddCacheHost with parameters provider: '{0}' , connectionString: '{1}' ,serviceAccount: '{2}'.", provider, connectionString, serviceAccount);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Add-CacheHost");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("Account", serviceAccount);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83363u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed AddCacheHost with parameters provider: '{0}' , connectionString: '{1}' ,serviceAccount: '{2}'.", provider, connectionString, serviceAccount);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83392u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing AddCacheHost with parameters provider: '{0}' , connectionString: '{1}' , serviceAccount: '{2}'. Exception: '{3}' ", provider, connectionString, serviceAccount, ex.ToString());
			throw;
		}
	}

	internal static void AddCacheAdmin(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83393u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling AddCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Add-CacheAdmin");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83394u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed  AddCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83395u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing AddCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void StopCacheHost(string provider, string connectionString, string hostName, int cachePort)
	{
		StopCacheHost(provider, connectionString, hostName, cachePort, bGraceFul: true);
	}

	internal static void StopCacheHost(string provider, string connectionString, string hostName, int cachePort, bool bGraceFul)
	{
		try
		{
			ULS.SendTraceTag(83396u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling StopCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
			ServiceStatus cacheHostStatus = GetCacheHostStatus(provider, connectionString, hostName, cachePort);
			if (cacheHostStatus == ServiceStatus.Down || cacheHostStatus == ServiceStatus.Stopping)
			{
				ULS.SendTraceTag(262983u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Cache host '{0}' : is already stopped ...", hostName);
				return;
			}
			int countOfRunningCacheHosts = GetCountOfRunningCacheHosts(provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Stop-CacheHost");
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CachePort", cachePort);
				if (countOfRunningCacheHosts > 1 && bGraceFul)
				{
					command.Parameters.Add("Graceful");
				}
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83397u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed StopCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}', cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83398u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing StopCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. Exception: '{4}'.", provider, connectionString, hostName, cachePort, ex.ToString());
			throw;
		}
	}

	internal static void UnregisterCacheHost(string provider, string connectionString, string hostName)
	{
		try
		{
			ULS.SendTraceTag(83399u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling UnregisterCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}'.", provider, connectionString, hostName);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Unregister-CacheHost");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("RemoveServicePermissions");
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83400u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed UnregisterCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}'.", provider, connectionString, hostName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83401u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing UnregisterCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}'.Exception: '{3}'.", provider, connectionString, hostName, ex.ToString());
			throw;
		}
	}

	internal static void RemoveCacheHost(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83402u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RemoveCacheHost with parameters provider: '{0}' , connectionString: '{1}'", provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Remove-CacheHost");
				pipeline.Commands.Add(item);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83403u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed RemoveCacheHost with parameters provider: '{0}' , connectionString: '{1}'", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83404u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing RemoveCacheHost with parameters provider: '{0}' , connectionString: '{1}'. Exception '{2}'", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void RemoveCacheAdmin(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83405u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RemoveCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Remove-CacheAdmin");
				pipeline.Commands.Add(item);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83406u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed  RemoveCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83407u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing RemoveCacheAdmin with parameters provider: '{0}' , connectionString: '{1}'. Exception '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void StartCacheHost(string provider, string connectionString, string hostName, int cachePort)
	{
		try
		{
			ULS.SendTraceTag(83408u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling StartCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}', cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
			ServiceStatus cacheHostStatus = GetCacheHostStatus(provider, connectionString, hostName, cachePort);
			if (cacheHostStatus == ServiceStatus.Up || cacheHostStatus == ServiceStatus.Starting)
			{
				ULS.SendTraceTag(262984u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Cache host '{0}' : is already running ...", hostName);
				return;
			}
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Start-CacheHost");
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CachePort", cachePort);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83409u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed StartCacheHost with parameters provider '{0}' , connectionString '{1}' , hostName '{2}' , cachePort '{3}' ", provider, connectionString, hostName, cachePort);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83410u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing StartCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. Exception: '{4}'.", provider, connectionString, hostName, cachePort, ex.ToString());
			throw;
		}
	}

	private static Collection<HostInfo> GetCacheHost(string provider, string connectionString, string hostName, int cachePort)
	{
		try
		{
			ULS.SendTraceTag(83411u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheHost with parameters provider: '{0}' , connectionString: '{1}', hostName: '{2}' , cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheHost");
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CachePort", cachePort);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<HostInfo> result = ConvertResultsHelper<HostInfo>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(83412u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83413u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while  executing GetCacheHost with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. Exception '{4}'.", provider, connectionString, hostName, cachePort, ex.ToString());
			throw;
		}
	}

	internal static ServiceStatus GetCacheHostStatus(string provider, string connectionString, string hostName, int cachePort)
	{
		try
		{
			ULS.SendTraceTag(83414u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheHostStatus with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}' ", provider, connectionString, hostName, cachePort);
			Collection<HostInfo> cacheHost = GetCacheHost(provider, connectionString, hostName, cachePort);
			if (cacheHost != null && cacheHost.Count > 0)
			{
				ULS.SendTraceTag(83415u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheHostStatus with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. The service staus is '{4}' ", provider, connectionString, hostName, cachePort, cacheHost[0].Status);
				return cacheHost[0].Status;
			}
			ULS.SendTraceTag(83416u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheHostStatus with parameters provider '{0}' ,connectionString '{1}' , hostName '{2}' , cachePort '{3}'. The service staus is '{4}'. ", provider, connectionString, hostName, cachePort, ServiceStatus.Unknown.ToString());
			return ServiceStatus.Unknown;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83417u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing GetCacheHostStatuswith parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. Exception: '{4}'. ", provider, connectionString, hostName, cachePort, ex.ToString());
			throw;
		}
	}

	private static Collection<HostInfo> GetAllCacheHost(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83418u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetAllCacheHost with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Get-CacheHost");
				pipeline.Commands.Add(item);
				results = pipeline.Invoke();
			}
			Collection<HostInfo> result = ConvertResultsHelper<HostInfo>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(83419u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Succeessfully executed GetAllCacheHost with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83420u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetAllCacheHost with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static int GetCountOfRunningCacheHosts(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83421u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCountOfRunningCacheHosts with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			int num = 0;
			Collection<HostInfo> allCacheHost = GetAllCacheHost(provider, connectionString);
			foreach (HostInfo item in allCacheHost)
			{
				if (item.Status == ServiceStatus.Up)
				{
					num++;
				}
			}
			ULS.SendTraceTag(83422u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCountOfRunningCacheHosts with parameters provider: '{0}' , connectionString: '{1}'. Number of Cache hosts running '{2}'.", provider, connectionString, num);
			return num;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83423u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetCountOfRunningCacheHosts with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void CreateSPDistributedItemContainer(string provider, string connectionString, string cacheName, SPDistributedItemsContainerAttributes attribs, bool enableHA)
	{
		RunWithExceptionRetries(delegate
		{
			try
			{
				ULS.SendTraceTag(83424u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling CreateSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. ", provider, connectionString, cacheName);
				using (Pipeline pipeline = GetPipeLine(provider, connectionString))
				{
					Command command = new Command("New-Cache");
					int num = 0;
					string value = "false";
					if ((attribs & SPDistributedItemsContainerAttributes.HAEnabled) == SPDistributedItemsContainerAttributes.HAEnabled && enableHA)
					{
						num = 1;
						command.Parameters.Add("Force");
					}
					if ((attribs & SPDistributedItemsContainerAttributes.NotificationsEnabled) == SPDistributedItemsContainerAttributes.NotificationsEnabled)
					{
						value = "true";
					}
					if ((attribs & SPDistributedItemsContainerAttributes.NoEviction) == SPDistributedItemsContainerAttributes.NoEviction)
					{
						command.Parameters.Add("Eviction", "None");
					}
					command.Parameters.Add("CacheName", cacheName);
					command.Parameters.Add("Secondaries", num);
					command.Parameters.Add("NotificationsEnabled", value);
					command.Parameters.Add("Force");
					pipeline.Commands.Add(command);
					pipeline.Invoke();
				}
				ULS.SendTraceTag(83425u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed CreateSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. ", provider, connectionString, cacheName);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(83426u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while  executing CreateSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. Exception: '{3}'.", provider, connectionString, cacheName, ex.ToString());
				throw;
			}
		});
	}

	internal static void RemoveSPDistributedItemContainer(string provider, string connectionString, string cacheName)
	{
		try
		{
			ULS.SendTraceTag(83427u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RemoveSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. ", provider, connectionString, cacheName);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Remove-Cache");
				command.Parameters.Add("Provider", provider);
				command.Parameters.Add("ConnectionString", connectionString);
				command.Parameters.Add("CacheName", cacheName);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(83456u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed  RemoveSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. ", provider, connectionString, cacheName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83457u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Unexpected error while executing  RemoveSPDistributedItemContainer with parameters provider: '{0}' , connectionString: '{1}', cacheName: '{2}'. Exception '{3}'. ", provider, connectionString, cacheName, ex.ToString());
			throw;
		}
	}

	internal static Collection<CacheInfo> GetAllCaches(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(83458u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetAllCaches with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Get-Cache");
				pipeline.Commands.Add(item);
				results = pipeline.Invoke();
			}
			Collection<CacheInfo> result = ConvertResultsHelper<CacheInfo>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(83459u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Succeessfully executed GetAllCaches with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83460u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetAllCaches with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	private static bool CheckIfAccountAlreadyHasAccess(string provider, string connectionString, string accountToCheck)
	{
		Collection<string> cacheAllowedClientAccounts = GetCacheAllowedClientAccounts(provider, connectionString);
		if (cacheAllowedClientAccounts == null || cacheAllowedClientAccounts.Count == 0)
		{
			return false;
		}
		foreach (string item in cacheAllowedClientAccounts)
		{
			if (string.Compare(item, accountToCheck, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static Collection<string> GetCacheAllowedClientAccounts(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(131340u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheAllowedClientAccounts with parameters provider: '{0}' , connectionString: '{1}' .", provider, connectionString);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Get-CacheAllowedClientAccounts");
				pipeline.Commands.Add(item);
				results = pipeline.Invoke();
			}
			Collection<string> result = ConvertResultsHelper<string>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(131341u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheAllowedClientAccounts with parameters provider: '{0}' , connectionString: '{1}' .", provider, connectionString);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(131342u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetCacheAllowedClientAccounts with parameters provider: '{0}' , connectionString: '{1}' . Exception: '{2}' ", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void GrantAccessToClientAccount(string provider, string connectionString, string account)
	{
		try
		{
			ULS.SendTraceTag(131343u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GrantCacheAllowedClientAccount with parameters provider: '{0}' , connectionString: '{1}' , account: '{2}'.", provider, connectionString, account);
			if (CheckIfAccountAlreadyHasAccess(provider, connectionString, account))
			{
				ULS.SendTraceTag(131344u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "GrantCacheAllowedClientAccount:: Account: '{0}'. is already present.", account);
				return;
			}
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Grant-CacheAllowedClientAccount");
				command.Parameters.Add("Account", account);
				command.Parameters.Add("Force");
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(131345u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GrantCacheAllowedClientAccount with parameters provider: '{0}' , connectionString: '{1}' , account: '{2}'.", provider, connectionString, account);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(131346u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GrantCacheAllowedClientAccount with parameters provider: '{0}' , connectionString: '{1}' , account: '{2}'. Exception: '{3}' ", provider, connectionString, account, ex.ToString());
			throw;
		}
	}

	internal static void RevokeAccessToClientAccount(string provider, string connectionString, string account)
	{
		try
		{
			ULS.SendTraceTag(131347u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling RevokeAccessToClientAccount with parameters provider: '{0}' , connectionString: '{1}' , account: '{2}'.", provider, connectionString, account);
			if (!CheckIfAccountAlreadyHasAccess(provider, connectionString, account))
			{
				ULS.SendTraceTag(131348u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "RevokeAccessToClientAccount:: Account: '{0}'. is not present.", account);
				return;
			}
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Revoke-CacheAllowedClientAccount");
				command.Parameters.Add("Account", account);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(131349u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed RevokeAccessToClientAccount with parameters provider: '{0}' , connectionString: '{1}' ,account: '{2}'.", provider, connectionString, account);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(131350u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing RevokeAccessToClientAccount with parameters provider: '{0}' , connectionString: '{1}' , account: '{2}'. Exception: '{3}' ", provider, connectionString, account, ex.ToString());
			throw;
		}
	}

	internal static void SetCacheClusterSecurity(string provider, string connectionString)
	{
		string securityMode = "Transport";
		string protectionLevel = "EncryptAndSign";
		SetCacheClusterSecurity(provider, connectionString, securityMode, protectionLevel);
	}

	internal static void SetCacheClusterSecurity(string provider, string connectionString, string securityMode, string protectionLevel)
	{
		try
		{
			ULS.SendTraceTag(131351u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling SetCacheClusterSecurity with parameters provider: '{0}' , connectionString: '{1}' , securityMode: '{2}'  , protectionLevel: '{3}'  ", provider, connectionString, securityMode, protectionLevel);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Set-CacheClusterSecurity");
				command.Parameters.Add("SecurityMode", securityMode);
				command.Parameters.Add("ProtectionLevel", protectionLevel);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(131352u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed SetCacheClusterSecurity with parameters provider: '{0}' , connectionString: '{1}' , securityMode: '{2}' , protectionLevel: '{3}'", provider, connectionString, securityMode, protectionLevel);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(131353u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing SetCacheClusterSecurity with parameters provider: '{0}' , connectionString: '{1}' , securityMode: '{2}' , protectionLevel: '{3}' Exception: '{4}' ", provider, connectionString, securityMode, protectionLevel, ex.ToString());
			throw;
		}
	}

	internal static void UpdateCacheHostAllowedVersions(string provider, string connectionString, string version)
	{
		try
		{
			ULS.SendTraceTag(909974u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling UpdateCacheHostAllowedVersions with parameters version: '{0}'.", version);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Update-CacheHostAllowedVersions");
				command.Parameters.Add("EndClientVersion", version);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(909975u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed UpdateCacheHostAllowedVersions with parameters version: '{0}'.", version);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(909976u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while  executing UpdateCacheHostAllowedVersions with parameters version: '{0}'. Exception '{1}'.", version, ex.ToString());
			throw;
		}
	}

	internal static void StartCacheCluster(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(1442082u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling StartCacheCluster with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Start-CacheCluster");
				pipeline.Commands.Add(item);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(1442083u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Succeessfully executed StartCacheCluster with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1442112u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing StartCacheCluster with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static void EnsureCacheHostStart(string provider, string connectionString, string hostName, int cachePort)
	{
		try
		{
			ULS.SendTraceTag(1442113u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling EnsureCacheHostStart with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			if (GetCountOfRunningCacheHosts(provider, connectionString) == 0)
			{
				try
				{
					StartCacheCluster(provider, connectionString);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1442114u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing EnsureCacheHostStart with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
					throw;
				}
			}
			if (GetCacheHostStatus(provider, connectionString, hostName, cachePort) == ServiceStatus.Down)
			{
				StartCacheHost(provider, connectionString, hostName, cachePort);
			}
			ULS.SendTraceTag(1442115u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Succeessfully executed EnsureCacheHostStart with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1442116u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing EnsureCacheHostStart with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex2.ToString());
			throw;
		}
	}

	internal static Collection<HostConfig> GetCacheHostConfig(string provider, string connectionString, string hostName, int cachePort)
	{
		try
		{
			ULS.SendTraceTag(1878179u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}' ", provider, connectionString, hostName, cachePort);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheHostConfig");
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CachePort", cachePort);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<HostConfig> result = ConvertResultsHelper<HostConfig>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(1878208u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'.", provider, connectionString, hostName, cachePort);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1878209u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing GetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}'. Exception: '{4}'. ", provider, connectionString, hostName, cachePort, ex.ToString());
			throw;
		}
	}

	internal static void SetCacheHostConfig(string provider, string connectionString, string hostName, int cachePort, uint cacheSize)
	{
		try
		{
			ULS.SendTraceTag(2451661u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling SetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}', cacheSize: '{4}'.", provider, connectionString, hostName, cachePort, cacheSize);
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Set-CacheHostConfig");
				command.Parameters.Add("HostName", hostName);
				command.Parameters.Add("CachePort", cachePort);
				command.Parameters.Add("CacheSize", cacheSize);
				pipeline.Commands.Add(command);
				pipeline.Invoke();
			}
			ULS.SendTraceTag(2451662u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed SetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}', cacheSize: '{4}'.", provider, connectionString, hostName, cachePort, cacheSize);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2451663u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing SetCacheHostConfig with parameters provider: '{0}' , connectionString: '{1}' , hostName: '{2}' , cachePort: '{3}', cacheSize: '{4}'. Exception: '{5}'. ", provider, connectionString, hostName, cachePort, cacheSize, ex.ToString());
			throw;
		}
	}

	internal static Collection<CacheConfig> GetCacheConfig(string provider, string connectionString, string cacheName)
	{
		try
		{
			ULS.SendTraceTag(1878210u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheConfig with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheConfig");
				command.Parameters.Add("CacheName", cacheName);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<CacheConfig> result = ConvertResultsHelper<CacheConfig>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(1878211u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheConfig with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1878212u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing GetCacheConfig with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' . Exception: '{3}'. ", provider, connectionString, cacheName, ex.ToString());
			throw;
		}
	}

	internal static Collection<NamedCacheStats> GetCacheStatistics(string provider, string connectionString, string cacheName)
	{
		try
		{
			ULS.SendTraceTag(1878213u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheStatistics with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheStatistics");
				command.Parameters.Add("CacheName", cacheName);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<NamedCacheStats> result = ConvertResultsHelper<NamedCacheStats>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(1878214u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheStatistics with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1878215u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing GetCacheStatistics with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' . Exception: '{3}'. ", provider, connectionString, cacheName, ex.ToString());
			throw;
		}
	}

	internal static Collection<ClusterHealth> GetCacheClusterHealth(string provider, string connectionString)
	{
		try
		{
			ULS.SendTraceTag(1878216u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheClusterHealth with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command item = new Command("Get-CacheClusterHealth");
				pipeline.Commands.Add(item);
				results = pipeline.Invoke();
			}
			Collection<ClusterHealth> result = ConvertResultsHelper<ClusterHealth>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(1878217u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheClusterHealth with parameters provider: '{0}' , connectionString: '{1}'.", provider, connectionString);
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1878218u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error while executing GetCacheClusterHealth with parameters provider: '{0}' , connectionString: '{1}'. Exception: '{2}'.", provider, connectionString, ex.ToString());
			throw;
		}
	}

	internal static List<string> GetCacheRegions(string provider, string connectionString, string cacheName)
	{
		try
		{
			ULS.SendTraceTag(2171478u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Calling GetCacheRegions with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			Collection<PSObject> results = null;
			using (Pipeline pipeline = GetPipeLine(provider, connectionString))
			{
				Command command = new Command("Get-CacheRegion");
				command.Parameters.Add("CacheName", cacheName);
				pipeline.Commands.Add(command);
				results = pipeline.Invoke();
			}
			Collection<Microsoft.ApplicationServer.Caching.AdminApi.RegionInfo> collection = ConvertResultsHelper<Microsoft.ApplicationServer.Caching.AdminApi.RegionInfo>.ConvertResultsToVelocityObject(results);
			ULS.SendTraceTag(2171479u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Successfully executed GetCacheRegions with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' .", provider, connectionString, cacheName);
			List<string> list = new List<string>();
			foreach (Microsoft.ApplicationServer.Caching.AdminApi.RegionInfo item in collection)
			{
				list.Add(item.RegionName);
			}
			return list;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2171480u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected error While  executing GetCacheRegions with parameters provider: '{0}' , connectionString: '{1}' , cacheName: '{2}' . Exception: '{3}'. ", provider, connectionString, cacheName, ex.ToString());
			throw;
		}
	}

	private static void RunWithExceptionRetries(CodeToRunWithRetries codeToRunWithExceptionRetries)
	{
		RunWithExceptionRetries(5, codeToRunWithExceptionRetries);
	}

	private static void RunWithExceptionRetries(int maxAttempts, CodeToRunWithRetries codeToRunWithRetries)
	{
		RunWithRetries<Exception>(maxAttempts, codeToRunWithRetries);
	}

	private static void RunWithRetries<T>(int maxAttempts, CodeToRunWithRetries codeToRunWithRetries)
	{
		if (maxAttempts < 1)
		{
			throw new ArgumentOutOfRangeException("maxAttempts");
		}
		int num = 1;
		while (true)
		{
			try
			{
				codeToRunWithRetries();
				break;
			}
			catch (RuntimeException ex)
			{
				if (ex.InnerException is T && num++ < maxAttempts)
				{
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			catch (Exception ex2)
			{
				if (ex2 is T && num++ < maxAttempts)
				{
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
		}
	}
}
