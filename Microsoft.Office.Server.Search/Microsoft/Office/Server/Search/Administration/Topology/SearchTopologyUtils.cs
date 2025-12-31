using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.NetworkInformation;
using System.Security.Cryptography;
using System.ServiceModel;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using Microsoft.Ceres.HostController.WcfClient;
using Microsoft.Ceres.HostController.WcfTypes;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchTopologyUtils
{
	public static TimeSpan NodeActionTimeout = TimeSpan.FromMinutes(5.0);

	public static TimeSpan NodeActionSleep = TimeSpan.FromSeconds(5.0);

	internal static ISharePointConfigurationPersistenceLayer ConfigPersistenceLayerOverride { private get; set; }

	public static WcfHostControllerClient ConnectHostController(string serverName)
	{
		return ConnectHostController(serverName, NodeActionTimeout, NodeActionSleep);
	}

	public static WcfHostControllerClient ConnectHostController(string serverName, TimeSpan nodeActionTimeout, TimeSpan nodeActionSleep)
	{
		Uri uri = new Uri(string.Format("net.tcp://{0}/ceres/hostcontroller/nettcp", serverName, 17001));
		DuplexChannelFactory<IHostController> channelFactory = WcfClientConfiguration.CreateDefaultChannelFactory(uri, secure: true);
		SharePointServiceConfigurator channelConfigurator = new SharePointServiceConfigurator();
		SearchRuntimeService service = SearchRuntimeService.GetService(SPFarm.Local);
		EndpointAddress endpointAddress = ((!(service != null) || !(service.ProcessIdentity != null) || service.ProcessIdentity.Username == null) ? new EndpointAddress(uri) : new EndpointAddress(uri, EndpointIdentity.CreateUpnIdentity(service.ProcessIdentity.Username)));
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (true)
		{
			WcfHostControllerClient wcfHostControllerClient = null;
			bool flag = true;
			try
			{
				wcfHostControllerClient = new WcfHostControllerClient(channelFactory, channelConfigurator, endpointAddress, TimeSpan.FromMinutes(1.0));
				IHostController hostController = wcfHostControllerClient.HostController;
				hostController.GetHostInformation();
				flag = false;
				return wcfHostControllerClient;
			}
			catch (CommunicationException)
			{
				if (stopwatch.ElapsedMilliseconds > nodeActionTimeout.Milliseconds)
				{
					throw;
				}
				Thread.Sleep(nodeActionSleep.Milliseconds);
			}
			finally
			{
				if (wcfHostControllerClient != null && flag)
				{
					wcfHostControllerClient.Dispose();
				}
			}
		}
	}

	public static bool DeleteAllActiveNodes(SearchServiceApplication searchApp)
	{
		string text = GenerateSystemName(searchApp.ApplicationName);
		string jobName = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition.GetJobName(text);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition job = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition.GetJob(text);
		if (job != null)
		{
			ULS.SendTraceTag(1861584u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Another instance of {0} is already running. Killing the timerjob and before we start a new one.", job.Name);
			job.DeleteJob();
		}
		SPServiceInstance sPServiceInstance = SearchService.Service.Instances.FirstOrDefault((SPServiceInstance ssi) => ssi is SearchServiceInstance && ssi.Status == SPObjectStatus.Online);
		if (sPServiceInstance == null || sPServiceInstance.Server == null)
		{
			Exception ex = new Exception(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoSearchServiceInstances));
			ULS.SendExceptionTag(2233878u, ULSCat.msoulscat_SEARCH_Admin, ex, "DeleteAllActiveNodes. Could not find a server with enabled Search Service Instance to start the RemoveAllNodes timer job.");
			throw ex;
		}
		DateTime startTime = DateTime.Now.ToUniversalTime();
		ULS.SendTraceTag(2446084u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting the RemoveAllNodes timer job. System Name : {0}, Server Name {1}", text, sPServiceInstance.Server.Name);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition removeAllNodesInSystemTimerJob = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition(text, sPServiceInstance.Server);
		removeAllNodesInSystemTimerJob.RunNow();
		while (!(from SPJobHistory j in SearchService.Service.JobHistoryEntries
			where j.JobDefinitionId == removeAllNodesInSystemTimerJob.Id && j.StartTime > startTime
			select j).Any())
		{
			ULS.SendTraceTag(2446085u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Waiting for RemoveAllNodes timer job to finish");
			Thread.Sleep(10000);
		}
		ULS.SendTraceTag(1861585u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Completed executing timerjob : {0}", jobName);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData.GetInstance(text);
		bool returnValue = instance.ReturnValue;
		instance.DeleteExistingObject();
		return returnValue;
	}

	public static void CleanupOrphanNodesInSystem(SearchServiceApplication searchApp)
	{
		lock (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.StaticMutex)
		{
			IEnumerable<string> nodesInConstellation = GetConstellationNodeNames(searchApp.SearchTopologyManager);
			string systemName = GenerateSystemName(searchApp.ApplicationName);
			ULS.SendTraceTag(2412686u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Cleaning up Orphan nodes in system : {0}", systemName);
			Parallel.ForEach(SPFarm.Local.Servers, delegate(SPServer farmServer)
			{
				try
				{
					SearchRuntimeServiceInstance serviceInstanceOnServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstanceOnServer<SearchRuntimeServiceInstance>(farmServer.Name);
					if (serviceInstanceOnServer == null)
					{
						ULS.SendTraceTag(2412687u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "HostController Service not found in server {0}", farmServer.Name);
						return;
					}
					if (serviceInstanceOnServer.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(2412688u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "HostController Service not online in server {0}", farmServer.Name);
						return;
					}
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException)
				{
					throw;
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(2412689u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not find HostController Service in server {0}. Skipping the server. Exception : {1}", farmServer.Name, ex3);
					return;
				}
				ULS.SendTraceTag(2412690u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Connecting to Server {0}", farmServer.Name);
				IHostController hostController = null;
				try
				{
					hostController = searchApp.SearchTopologyManager.Admin.GetHostController(farmServer.Name, farmServer.Id);
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException)
				{
					throw;
				}
				catch (Exception ex6)
				{
					ULS.SendTraceTag(2412691u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to connect to Host controller in Server : {0}. Exception : {1}", farmServer.Name, ex6);
					return;
				}
				ICollection<string> nodeNames = hostController.GetNodeNames(systemName);
				ULS.SendTraceTag(2412692u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format("[ HostController ] Nodes : {0}", string.Join(", ", nodeNames)));
				List<string> nodesInTopology = (from components in searchApp.ActiveTopology.GetComponents()
					where components.ServerId.Equals(farmServer.Id) && components.GetType() != typeof(CrawlComponent)
					select components.Name).ToList();
				ULS.SendTraceTag(2412693u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format("[ SearchTopology ] Nodes : {0}", string.Join(", ", nodesInTopology)));
				ULS.SendTraceTag(2412694u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format("[ Constellation ] Nodes : {0}", string.Join(", ", nodesInConstellation)));
				IEnumerable<string> enumerable = nodeNames.Where((string x) => !nodesInTopology.Any((string text) => text.Equals(x)) && !nodesInConstellation.Contains(x));
				if (enumerable.Count() > 0)
				{
					ULS.SendTraceTag(2412695u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0} orphan nodes detected in server {1}. Orphan nodes : [ {2} ]", enumerable.Count(), farmServer.Name, string.Join(", ", enumerable));
				}
				foreach (string item in enumerable)
				{
					ULS.SendTraceTag(2412696u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing Orphan node {0} from server {1} under system {2}", item, farmServer.Name, systemName);
					try
					{
						hostController.KillNode(systemName, item);
						hostController.RemoveNode(systemName, item);
					}
					catch (Exception)
					{
						ULS.SendTraceTag(2412697u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to remove Orphan node {0} from server {1} under system {2}", item, farmServer.Name, systemName);
					}
				}
			});
			ULS.SendTraceTag(2412698u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Cleanup of orphan nodes completed in system : {0}", systemName);
		}
	}

	public static void CleanupOrphanSystem(SearchServiceInstance searchServiceInstance)
	{
		IHostController hostController = null;
		string name = searchServiceInstance.Server.Name;
		ULS.SendTraceTag(2461857u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Cleanup of Orphan Systems in server {0}", name);
		try
		{
			hostController = ConnectHostController(name).HostController;
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2461858u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to connect to Host controller in Server : {0}. Exception : {1}", name, ex3);
			return;
		}
		if (hostController == null)
		{
			ULS.SendTraceTag(2461859u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to connect to Host controller in Server : {0}.", name);
			return;
		}
		ICollection<string> systemNames = hostController.GetSystemNames();
		IEnumerable<string> allValidSystemNames = GetAllSystemNames();
		IEnumerable<string> enumerable = systemNames.Where((string x) => !allValidSystemNames.Any((string text) => text.Equals(x)));
		if (enumerable.Count() > 0)
		{
			ULS.SendTraceTag(2461888u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Orphan Systems Detected :[ {0} ] [ {1} ]", string.Join(", ", enumerable), string.Join(", ", allValidSystemNames));
		}
		foreach (string item in enumerable)
		{
			try
			{
				ULS.SendTraceTag(2461889u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Cleanup - Removing Orphan System : {0}", item);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(2461890u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to remove Orphan System {0} in Server : {1}. Exception : {2}", item, searchServiceInstance.Server.Name, ex4);
			}
		}
	}

	public static IEnumerable<string> GetAllSystemNames()
	{
		return SearchService.GetService(SPFarm.Local).SearchServiceApplications.Select((SearchServiceApplication ssa) => GenerateSystemName(ssa.ApplicationName)).ToList();
	}

	public static IEnumerable<string> GetConstellationNodeNames(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
	{
		List<string> list = new List<string>();
		ISharePointConfigurationPersistenceLayer configPersistenceLayer = GetConfigPersistenceLayer(manager.SearchApplicationAccessor.ApplicationName);
		long highestVersionNumber = configPersistenceLayer.GetHighestVersionNumber("AdminComponent", "Constellation");
		string text = configPersistenceLayer.RetrieveConfigurationFromDatabaseAsString("AdminComponent", highestVersionNumber, "Constellation");
		if (text == null)
		{
			return list;
		}
		using XmlReader reader = CreateNonResolvingXmlReaderReadingFromString(text);
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.Load(reader);
		XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("node");
		for (int i = 0; i < elementsByTagName.Count; i++)
		{
			XmlNode xmlNode = elementsByTagName[i];
			if (xmlNode != null && xmlNode.Attributes != null)
			{
				list.Add(xmlNode.Attributes["name"].Value);
			}
		}
		return list;
	}

	private static ISharePointConfigurationPersistenceLayer GetConfigPersistenceLayer(string applicationName)
	{
		return ConfigPersistenceLayerOverride ?? new SharePointConfigurationPersistenceLayer(applicationName);
	}

	private static XmlReader CreateNonResolvingXmlReaderReadingFromString(string constellationData)
	{
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.XmlResolver = null;
		xmlReaderSettings.CloseInput = true;
		XmlReaderSettings settings = xmlReaderSettings;
		return XmlReader.Create(new StringReader(constellationData), settings);
	}

	public static string GenerateSystemName(string searchAppName)
	{
		using HashAlgorithm hashAlgorithm = HashAlgorithm.Create("SHA256");
		byte[] bytes = Encoding.UTF8.GetBytes(searchAppName);
		byte[] array = hashAlgorithm.ComputeHash(bytes);
		return BitConverter.ToString(array, 1, 3).Replace("-", "");
	}

	public static bool IsServerAlive(string serverName)
	{
		Ping ping = new Ping();
		PingOptions pingOptions = new PingOptions();
		pingOptions.DontFragment = true;
		string s = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa";
		byte[] bytes = Encoding.ASCII.GetBytes(s);
		int timeout = 120;
		PingReply pingReply = ping.Send(serverName, timeout, bytes, pingOptions);
		if (pingReply != null)
		{
			return pingReply.Status == IPStatus.Success;
		}
		return false;
	}

	internal static void ValidateHostControllerStatusOnSearchHosts(List<Component> components)
	{
		List<string> list = new List<string>();
		foreach (string item in components.Select((Component component) => component.ServerName).Distinct())
		{
			if (Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(item))
			{
				ULS.SendTraceTag(2397789u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Successfully connect to Hostcontroller on server {0}.", item);
				continue;
			}
			StartHostControllerOnServer(item, force: true);
			if (!Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(item))
			{
				ULS.SendTraceTag(2397790u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Can't connect to Hostcontroller on server {0} after explicitly provisioning the service instance.", item);
				list.Add(item);
			}
		}
		if (list.Count > 0)
		{
			if (!AdminNodesHostsReadyForRestore(components, list))
			{
				throw new InvalidOperationException("Hostcontroller services in all Admin nodes hosts can’t be accessed.");
			}
			if (!IndexNodesHostsReadyForRestore(components, list))
			{
				throw new InvalidOperationException("All Hostcontroller services in one or more index cluster can't be accessed.");
			}
		}
	}

	internal static void ValidateHostControllerStatusForConfigOnlyRestore(string serverName)
	{
		if (serverName == null)
		{
			throw new ArgumentNullException(serverName);
		}
		if (Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(serverName))
		{
			ULS.SendTraceTag(2397791u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Successfully connect to Hostcontroller on server {0}.", serverName);
			return;
		}
		StartHostControllerOnServer(serverName, force: true);
		if (!Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(serverName))
		{
			throw new InvalidOperationException("Can't connect to Hostcontroller on Admin component machine.");
		}
		ULS.SendTraceTag(2397792u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Successfully connect to Hostcontroller on server {0} after explicitly provisioning the service instance.", serverName);
	}

	private static void StartHostControllerOnServer(string serverName, bool force)
	{
		try
		{
			Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.StartHostControllerOnServer(serverName, force);
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2397793u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to provision SearchRuntimeServiceInstance on host {0}.\n{1}", serverName, ex3);
		}
	}

	private static bool AdminNodesHostsReadyForRestore(List<Component> components, List<string> unResponsiveHosts)
	{
		foreach (Component item in components.Where((Component component) => component.GetType() == typeof(AdminComponent)))
		{
			if (unResponsiveHosts.Contains(item.ServerName))
			{
				ULS.SendTraceTag(2397794u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not connect to Hostcontroller on Admin node host {0}.", item.ServerName);
				continue;
			}
			return true;
		}
		return false;
	}

	private static bool IndexNodesHostsReadyForRestore(List<Component> components, List<string> unResponsiveHosts)
	{
		IEnumerable<Component> enumerable = components.Where((Component component) => component.GetType() == typeof(IndexComponent));
		IEnumerable<string> enumerable2 = enumerable.Select((Component indexComponent) => indexComponent.Properties["IndexPartitionOrdinal"]).Distinct();
		bool flag = false;
		foreach (string item in enumerable2)
		{
			foreach (Component item2 in enumerable)
			{
				if (item2.Properties["IndexPartitionOrdinal"].Equals(item))
				{
					if (!unResponsiveHosts.Contains(item2.ServerName))
					{
						flag = true;
						break;
					}
					flag = false;
					ULS.SendTraceTag(2397795u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not connect to Hostcontroller in Index node host {0} : Index cluster {1}.", item2.ServerName, item);
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(2397824u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Could not connect to any Hostcontroller in Index cluster {0}.", item);
				return false;
			}
		}
		return flag;
	}

	public static IEnumerable<Component> GetDiff(ISearchTopology topologyA, ISearchTopology topologyB)
	{
		List<Component> source = topologyA.GetComponents().Cast<Component>().ToList();
		List<Component> previousTopologyComponents = topologyB.GetComponents().Cast<Component>().ToList();
		return source.Where((Component x) => !previousTopologyComponents.Any(x.EqualsDeployment));
	}

	internal static void StartSearchQueryAndSiteSettingsServiceInstance(string serverName)
	{
		try
		{
			SearchQueryAndSiteSettingsServiceInstance serviceInstanceOnServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstanceOnServer<SearchQueryAndSiteSettingsServiceInstance>(serverName);
			if (serviceInstanceOnServer != null && serviceInstanceOnServer.Status != SPObjectStatus.Online)
			{
				List<SearchQueryAndSiteSettingsServiceInstance> list = new List<SearchQueryAndSiteSettingsServiceInstance>();
				list.Add(serviceInstanceOnServer);
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(list);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4495494u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Topology - Got exception when attempting to start Search Query and Site Settings Service instance on server {0}: {1}", serverName, ex);
		}
	}

	public static void EnsureSearchQueryAndSiteSettingsServiceInstanceRunsOnHosts(IEnumerable<Component> components)
	{
		foreach (Component component in components)
		{
			StartSearchQueryAndSiteSettingsServiceInstance(component.ServerName);
		}
	}
}
