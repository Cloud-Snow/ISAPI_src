using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Configuration;
using System.Xml;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.Common.Utils.IO;
using Microsoft.Ceres.HostController.WcfClient;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.SharePoint.Administration;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("1743C12F-E276-4C5A-97EE-044248DE8D7A")]
[ReadPerformanceCounterPrivilege]
[StartEventTraceSessionPrivilege]
public sealed class SearchRuntimeServiceInstance : SPWindowsServiceInstance
{
	private const short HostControllerBasePort = 17000;

	private const string FirewallRuleName = "SharePoint Search";

	private const short FirewallRangeStart = 16500;

	private const short FirewallRangeEnd = 16519;

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchRuntimeService_TypeName_Text);

	internal static SearchRuntimeServiceInstance Local
	{
		get
		{
			if (null == SPServer.Local)
			{
				return null;
			}
			return SPServer.Local.ServiceInstances.GetValue<SearchRuntimeServiceInstance>();
		}
	}

	public long RepositoryVersion
	{
		get
		{
			try
			{
				WcfHostControllerClient wcfHostControllerClient = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ConnectHostController(base.Server.Address, TimeSpan.FromSeconds(2.0), TimeSpan.FromSeconds(1.0));
				return wcfHostControllerClient.HostController.GetRepositoryVersion();
			}
			catch (EndpointNotFoundException)
			{
				return -1L;
			}
		}
	}

	public string HostControllerURL => $"net.tcp://{base.Server.Address}/ceres/hostcontroller/nettcp";

	public Guid SearchServiceInstanceId => SearchServiceInstance.GetInstance(base.Server.Name).Id;

	public bool PrimaryHostController
	{
		get
		{
			SearchRuntimeService searchRuntimeService = base.Service as SearchRuntimeService;
			if (SearchRuntimeService.CompareHostControllerUrls(searchRuntimeService.PrimaryHostURL, HostControllerURL))
			{
				return true;
			}
			return false;
		}
	}

	public SearchRuntimeServiceInstance()
	{
	}

	public SearchRuntimeServiceInstance(string name, SPServer server, SearchRuntimeService service)
		: base(name, server, service)
	{
	}

	public override void Provision()
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		string hostControllerURL = HostControllerURL;
		SearchRuntimeService service = base.Service as SearchRuntimeService;
		if (service == null || service.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ServiceIsOffline));
		}
		SetPrimaryHostController(ref service, hostControllerURL);
		SPProcessIdentity searchServiceAccount = service.ProcessIdentity;
		if (searchServiceAccount == null)
		{
			throw new ArgumentNullException("service.ProcessIdentity");
		}
		string serviceAccountUserName = GetServiceAccountName(service, searchServiceAccount);
		if (SPServer.LocalServerRole != SPServerRole.SingleServer)
		{
			if (service.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceInstance.Provision: update the search service account to DefaultService Account.", delegate
				{
					if (searchServiceAccount.CurrentIdentityType != IdentityType.SpecificUser || !string.Equals(searchServiceAccount.Username, serviceAccountUserName, StringComparison.InvariantCultureIgnoreCase))
					{
						searchServiceAccount.CurrentIdentityType = IdentityType.SpecificUser;
						searchServiceAccount.Username = serviceAccountUserName;
						searchServiceAccount.Update();
					}
				}, delegate
				{
					searchServiceAccount = searchServiceAccount.Clone() as SPProcessIdentity;
				});
			}
		}
		else
		{
			SetServerAuthenticationPolicy("Never");
		}
		if (base.Status != SPObjectStatus.Provisioning)
		{
			base.Status = SPObjectStatus.Provisioning;
			Update();
		}
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
		}
		Stop();
		string defaultSearchDataDirectoryLocation = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DefaultSearchDataDirectoryLocation;
		string installationLocation = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.InstallationLocation;
		ConfigureDataDirectoryAcl(defaultSearchDataDirectoryLocation);
		string text = Path.Combine(defaultSearchDataDirectoryLocation, "Settings");
		if (!System.IO.Directory.Exists(text))
		{
			System.IO.Directory.CreateDirectory(text);
		}
		WriteHostControllerSettings(installationLocation, defaultSearchDataDirectoryLocation, text);
		WriteNodeRunnerSettings(installationLocation, text);
		SetParserServerAcl();
		UpdateNodeConfigurationAppSettings(appSettingsKeyValue: new KeyValuePair<string, string>("RegistryProductName", "Office Server\\16.0\\Search\\Ceres"), configurationFilePath: Path.Combine(installationLocation, "Search\\Resources\\Templates\\queryprocessingcomponent"));
		CreateFirewallRules();
		base.Provision();
		if (base.Status != SPObjectStatus.Online)
		{
			base.Status = SPObjectStatus.Online;
			Update();
		}
	}

	public override void Unprovision()
	{
		SPObjectStatus status = base.Status;
		try
		{
			if (base.Status != SPObjectStatus.Unprovisioning)
			{
				base.Status = SPObjectStatus.Unprovisioning;
				Update();
			}
			if (SPServer.Local != base.Server)
			{
				throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
			}
			DeleteFirewallRule();
			base.Unprovision();
			if (base.Status != SPObjectStatus.Disabled)
			{
				base.Status = SPObjectStatus.Disabled;
				Update();
			}
		}
		catch
		{
			ULS.SendTraceTag(2199692u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Changing status of SearchRuntimeServiceInstance back to '{0}'...", status.ToString());
			try
			{
				if (base.Status != status)
				{
					base.Status = status;
					Update();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2199693u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Changing status of SearchRuntimeServiceInstance '{0}' failed. {1}", status.ToString(), ex.ToString());
			}
			throw;
		}
	}

	public override void Delete()
	{
		try
		{
			if (SPServer.Local == base.Server)
			{
				TimeSpan timeSpan = TimeSpan.FromMinutes(5.0);
				FileUtils.DeleteDirectory(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DefaultSearchDataDirectoryLocation, (int)timeSpan.TotalMilliseconds);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2199694u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed to delete the search data directory {0}: {1}", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DefaultSearchDataDirectoryLocation, ex);
		}
		base.Delete();
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.Search == serverRole;
		}
		return true;
	}

	private string GetServiceAccountName(SearchRuntimeService service, SPProcessIdentity searchServiceAccount)
	{
		string text = null;
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905435u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			text = searchServiceAccount.Username;
		}
		else if (service.ProcessIdentity.CurrentIdentityType == IdentityType.SpecificUser || (SPServer.LocalServerRole != SPServerRole.SingleServer && service.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser))
		{
			bool flag = true;
			SPProcessAccount defaultServiceAccount = SPFarm.Local.DefaultServiceAccount;
			if (defaultServiceAccount != null)
			{
				text = defaultServiceAccount.LookupName();
				if (!string.IsNullOrEmpty(text))
				{
					flag = false;
				}
			}
			if (flag)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_NonBuiltinAccount));
			}
		}
		else
		{
			text = searchServiceAccount.Username;
		}
		return text;
	}

	private void SetPrimaryHostController(ref SearchRuntimeService service, string localHostControllerNetTcpUrl)
	{
		short num = 0;
		while (5 > num)
		{
			if (string.IsNullOrEmpty(service.PrimaryHostURL))
			{
				try
				{
					service.PrimaryHostURL = localHostControllerNetTcpUrl;
					service.Update(ensure: false);
					break;
				}
				catch (SPUpdatedConcurrencyException)
				{
					if (num >= 5)
					{
						throw;
					}
					service = base.Farm.GetObject(service.Id) as SearchRuntimeService;
				}
			}
			num++;
		}
	}

	private void WriteHostControllerSettings(string installationLocation, string dataDirectoryPath, string settingsDirectory)
	{
		string filePath = Path.Combine(settingsDirectory, "hostcontroller.ini");
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("HostId", base.Server.Id);
		dictionary.Add("RepositoryPath", Path.Combine(dataDirectoryPath, "Repository\\"));
		dictionary.Add("NodePath", Path.Combine(dataDirectoryPath, "Nodes\\"));
		dictionary.Add("RuntimePaths", Path.Combine(installationLocation, "Search\\Runtime\\"));
		dictionary.Add("InstalledAssembliesPaths", Path.Combine(installationLocation, "Search\\Resources\\Bundles\\"));
		dictionary.Add("TemplatePath", Path.Combine(installationLocation, "Search\\Resources\\Templates\\"));
		dictionary.Add("NativeLibraryPath", Path.Combine(installationLocation, "Search\\Native"));
		dictionary.Add("LogFile", Path.Combine(dataDirectoryPath, "Logs\\HostControllerService.log"));
		dictionary.Add("NodePortRangeStart", "17002");
		dictionary.Add("NodePortBlockSize", "20");
		dictionary.Add("AuthorizedGroups", "WSS_WPG;WSS_ADMIN_WPG");
		dictionary.Add("RegistryProductName", "Office Server\\16.0\\Search");
		IDictionary<string, object> settings = dictionary;
		Configuration config = ConfigurationManager.OpenExeConfiguration(Path.Combine(installationLocation, "Search\\HostController\\hostcontrollerservice.exe"));
		ServiceModelSectionGroup sectionGroup = ServiceModelSectionGroup.GetSectionGroup(config);
		if (sectionGroup != null)
		{
			foreach (ServiceElement service in sectionGroup.Services.Services)
			{
				foreach (BaseAddressElement baseAddress in service.Host.BaseAddresses)
				{
					baseAddress.BaseAddress = baseAddress.BaseAddress.Replace("localhost", base.Server.Address);
				}
			}
		}
		SettingsUtils.WriteSettingsToFile(filePath, settings);
	}

	private static void WriteNodeRunnerSettings(string installationLocation, string settingsDirectory)
	{
		string filePath = Path.Combine(settingsDirectory, "noderunner.ini");
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("memoryLimitMegabytes", "512");
		dictionary.Add("AuthorizedUsersGroup", "WSS_WPG");
		dictionary.Add("AuthorizedAdministratorsGroup", "WSS_ADMIN_WPG");
		dictionary.Add("RegistryProductName", "Office Server\\16.0\\Search");
		dictionary.Add("ProtectionLevel", "Sign");
		IDictionary<string, object> settings = dictionary;
		SettingsUtils.WriteSettingsToFile(filePath, settings);
	}

	private static void SetParserServerAcl()
	{
		NTAccount account = new SecurityIdentifier(WellKnownSidType.BuiltinUsersSid, null).Translate(typeof(NTAccount)) as NTAccount;
		SetDirectoryAcl(Path.Combine(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.InstallationLocation, "Search\\ParserServer"), account, FileSystemRights.ReadAndExecute);
	}

	private static void SetDirectoryAcl(string directoryPath, NTAccount account, FileSystemRights fileSystemRights)
	{
		if (!System.IO.Directory.Exists(directoryPath))
		{
			throw new DirectoryNotFoundException(directoryPath);
		}
		DirectorySecurity accessControl = System.IO.Directory.GetAccessControl(directoryPath);
		accessControl.AddAccessRule(new FileSystemAccessRule(account, fileSystemRights, InheritanceFlags.ObjectInherit, PropagationFlags.InheritOnly, AccessControlType.Allow));
		accessControl.AddAccessRule(new FileSystemAccessRule(account, fileSystemRights, InheritanceFlags.ContainerInherit, PropagationFlags.None, AccessControlType.Allow));
		System.IO.Directory.SetAccessControl(directoryPath, accessControl);
	}

	private static void SetServerAuthenticationPolicy(string value)
	{
		using RegistryKey registryKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64);
		RegistryKey registryKey2 = registryKey.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search", writable: true);
		if (registryKey2 != null)
		{
			registryKey2.SetValue("ServerAuthenticationPolicy", value);
			registryKey2.Close();
		}
	}

	private static void UpdateNodeConfigurationAppSettings(string configurationFilePath, KeyValuePair<string, string> appSettingsKeyValue)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlReader reader = XmlReader.Create(configurationFilePath))
		{
			xmlDocument.Load(reader);
		}
		XmlNode xmlNode = xmlDocument.SelectSingleNode("configuration/appSettings");
		if (xmlNode != null)
		{
			XmlElement xmlElement = (XmlElement)xmlNode.SelectSingleNode(string.Format("{0}[@{1}='{2}']", "add", "key", appSettingsKeyValue.Key));
			if (xmlElement != null)
			{
				xmlElement.SetAttribute("value", appSettingsKeyValue.Value);
			}
			else
			{
				XmlElement xmlElement2 = xmlDocument.CreateElement("add");
				xmlElement2.SetAttribute("key", appSettingsKeyValue.Key);
				xmlElement2.SetAttribute("value", appSettingsKeyValue.Value);
				xmlNode.AppendChild(xmlElement2);
			}
			xmlDocument.Save(configurationFilePath);
			return;
		}
		throw new Exception($"{configurationFilePath} file doesn't contain appSettings.");
	}

	private static void ConfigureDataDirectoryAcl(string dataDirectoryPath)
	{
		if (!System.IO.Directory.Exists(dataDirectoryPath))
		{
			System.IO.Directory.CreateDirectory(dataDirectoryPath);
			SetDirectoryAcl(dataDirectoryPath, new NTAccount("WSS_WPG"), FileSystemRights.FullControl);
		}
	}

	internal static void CreateFirewallRules()
	{
		List<int> list = new List<int>();
		List<string> addresses = new List<string>();
		for (int i = 16500; i <= 16519; i++)
		{
			list.Add(i);
		}
		Microsoft.Office.Server.Search.Administration.FirewallAssistant.CreateOpenTcpPortRule("SharePoint Search", addresses, list, edgeTraversal: false);
	}

	private static void DeleteFirewallRule()
	{
		Microsoft.Office.Server.Search.Administration.FirewallAssistant.DeleteRule("SharePoint Search");
	}
}
