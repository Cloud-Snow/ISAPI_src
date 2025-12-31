using System;
using System.Collections.Generic;
using System.Configuration;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Configuration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("8781768A-C85F-489d-B014-A983AAB74F60")]
[ServiceBehavior(IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SearchAdminWebServiceApplication : SPIisWebServiceApplication, Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService, Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication
{
	private Microsoft.Office.Server.Search.Administration.SearchApi searchApi;

	private SearchServiceApplication searchApp;

	protected override string InstallPath => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.InstallationLocation + "WebServices\\SearchAdmin";

	protected override string VirtualPath => "SearchAdmin.svc";

	public override Guid ApplicationClassId => new Guid("52547A3D-66ED-468e-B00A-8C4A3EC7D404");

	public override Version ApplicationVersion => new Version("1.0.0.0");

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceApplication_TypeName_Text);

	public override string DisplayName => string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceDisplayName), new object[1] { SearchApplication.DisplayName });

	private Microsoft.Office.Server.Search.Administration.SearchApi SearchApi
	{
		get
		{
			if (searchApi == null)
			{
				searchApi = GetSearchApi();
			}
			return searchApi;
		}
	}

	private SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApp == null)
			{
				Guid id = new Guid(base.Name);
				searchApp = SearchService.GetService(base.Farm).Applications.GetValue<SearchServiceApplication>(id);
			}
			return searchApp;
		}
	}

	Guid Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Id => base.Id;

	string Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Name => base.Name;

	SPService Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Service => base.Service;

	public SearchAdminWebServiceApplication()
	{
	}

	internal SearchAdminWebServiceApplication(string name, Microsoft.Office.Server.Search.Administration.SearchAdminWebService service, SPIisWebServiceApplicationPool applicationPool)
		: base(name, service, applicationPool)
	{
		Update();
		AddServiceEndpoint("", SPIisWebServiceBindingType.Https);
	}

	protected override void ProvisionInstances()
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServerFarm || SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			base.ProvisionInstances();
			return;
		}
		ULS.SendTraceTag(9303893u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Scheduling service application instance provisioning job for service application with name '{0}' and type '{1}'.", base.Name, GetType().FullName);
		List<ServiceApplicationInstanceProvisioningJobDefinition> list = new List<ServiceApplicationInstanceProvisioningJobDefinition>(ServiceInstances.Count);
		foreach (SPServiceInstance item in ServiceInstances.Where((SPServiceInstance serviceInstance) => serviceInstance.Status == SPObjectStatus.Online))
		{
			ServiceApplicationInstanceProvisioningJobDefinition serviceApplicationInstanceProvisioningJobDefinition = new ServiceApplicationInstanceProvisioningJobDefinition(this, item.Server, item.Id);
			list.Add(serviceApplicationInstanceProvisioningJobDefinition);
			serviceApplicationInstanceProvisioningJobDefinition.RunNow();
		}
		list.WaitForAllSharepointJobs(base.Id.ToString(), TimeSpan.FromMinutes(60.0));
	}

	internal Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService GetProxy(SPServer server)
	{
		SPIisWebServiceInstance value = server.ServiceInstances.GetValue<SearchAdminWebServiceInstance>();
		if (value == null)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceInstanceDoesNotExist), new object[1] { server.Address });
			throw new InvalidOperationException(message);
		}
		Uri endpointUri = DefaultEndpoint.GetEndpointUri(value);
		EndpointAddress address = new EndpointAddress(endpointUri);
		ChannelFactory<Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService> factory = CreateChannelFactory("");
		return factory.CreateChannelActingAsLoggedOnUser(address);
	}

	private ChannelFactory<Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService> CreateChannelFactory(string endpointConfigurationName)
	{
		string currentGenericSetupPath = SPUtility.GetCurrentGenericSetupPath("WebClients\\SearchAdmin");
		ExeConfigurationFileMap exeConfigurationFileMap = new ExeConfigurationFileMap();
		exeConfigurationFileMap.ExeConfigFilename = Path.Combine(currentGenericSetupPath, "client.config");
		Configuration config = ConfigurationManager.OpenMappedExeConfiguration(exeConfigurationFileMap, ConfigurationUserLevel.None);
		ServiceModelSectionGroup sectionGroup = ServiceModelSectionGroup.GetSectionGroup(config);
		string key = "contractType:Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService;name:" + endpointConfigurationName;
		ChannelEndpointElement endpointElement = sectionGroup.Client.Endpoints[key];
		BindingCollectionElement bindingCollectionElement = sectionGroup.Bindings.BindingCollections.Find((BindingCollectionElement item) => item.BindingName == endpointElement.Binding);
		List<IBindingConfigurationElement> list = new List<IBindingConfigurationElement>(bindingCollectionElement.ConfiguredBindings);
		IBindingConfigurationElement bindingConfigurationElement = list.Find((IBindingConfigurationElement item) => item.Name == endpointElement.BindingConfiguration);
		ConstructorInfo constructor = bindingCollectionElement.BindingType.GetConstructor(new Type[0]);
		Binding binding = (Binding)constructor.Invoke(new object[0]);
		bindingConfigurationElement.ApplyConfiguration(binding);
		ChannelFactory<Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService> channelFactory = new ChannelFactory<Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService>(binding);
		channelFactory.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
		return channelFactory;
	}

	public override void Delete()
	{
		Delete(force: false);
	}

	internal void Delete(bool force)
	{
		if (!force)
		{
			SearchServiceApplication searchApplication = SearchApplication;
			if (searchApplication != null && searchApplication.Status == SPObjectStatus.Online)
			{
				string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotBeDeletedException_FormatMessage), new object[2] { TypeName, DisplayName });
				throw new InvalidOperationException(message);
			}
		}
		base.Delete();
	}

	internal void EnsureProvisioned()
	{
		if (base.Status != SPObjectStatus.Online)
		{
			Provision();
			base.Status = SPObjectStatus.Online;
			Update();
		}
	}

	private Microsoft.Office.Server.Search.Administration.SearchApi GetSearchApi()
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(SearchApplication.ApplicationName);
	}

	public void IncreaseRegistryVersion()
	{
		SearchApi.IncreaseRegistryVersion();
	}

	public long ValidateApplicationPath(string path, long minFreeDiskSpace)
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateApplicationPath(path, minFreeDiskSpace);
	}

	public int GetVersion()
	{
		return SearchApi.GetVersion();
	}

	public int GetRegistryVersion()
	{
		return SearchApi.GetRegistryVersion();
	}

	public bool ReEncryptExistingPasswords(string oldMasterKey)
	{
		return SearchApi.ReEncryptExistingPasswords(oldMasterKey);
	}

	public bool SetProperty(string propertyName, object value)
	{
		return SearchApi.SetProperty(propertyName, value);
	}

	public object GetProperty(string propertyName)
	{
		return SearchApi.GetProperty(propertyName);
	}

	public int GetCrawlComponentRegistryVersion(string applicationName)
	{
		return SearchApi.GetCrawlComponentRegistryVersion(applicationName);
	}

	public int IncrementVersion(int versionIn)
	{
		return SearchApi.IncrementVersion(versionIn);
	}

	public int SetDefaultGatheringAccount(int versionIn, string account, string password)
	{
		return SearchApi.SetDefaultGatheringAccount(versionIn, account, password);
	}

	public ContentStateInternal GetContentState(int versionIn)
	{
		return SearchApi.GetContentState(versionIn);
	}

	public int SetRetryLimit(int versionIn, int retryLimit)
	{
		return SearchApi.SetRetryLimit(versionIn, retryLimit);
	}

	public int SetContentSourcesMetadata(int versionIn, string metadata)
	{
		return SearchApi.SetContentSourcesMetadata(versionIn, metadata);
	}

	public bool IsDeleteCrawlInProgress(int versionIn)
	{
		return SearchApi.IsDeleteCrawlInProgress(versionIn);
	}

	public ContentSourceDynamicPropsInternal RefreshContentSource(int versionIn, int id)
	{
		return SearchApi.RefreshContentSource(versionIn, id);
	}

	public int EditContentSource(int versionIn, string currentUser, int id, string name, string metadata, int hostDepth, int enumerationDepth, bool followDirectories, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddresses, byte[] fullCrawlTrigger, byte[] incCrawlTrigger, int crawlPriority, int refreshCrawls, bool enableContinuousCrawls)
	{
		return SearchApi.EditContentSource(versionIn, currentUser, id, name, metadata, hostDepth, enumerationDepth, followDirectories, startAddresses, fullCrawlTrigger, incCrawlTrigger, crawlPriority, refreshCrawls, enableContinuousCrawls);
	}

	public ContentSourceDynamicPropsInternal StartCrawl(int versionIn, string currentUser, int contentSource, int type)
	{
		return SearchApi.StartCrawl(versionIn, currentUser, contentSource, type);
	}

	public ContentSourceDynamicPropsInternal PauseCrawl(int versionIn, string currentUser, int contentSource)
	{
		return SearchApi.PauseCrawl(versionIn, currentUser, contentSource);
	}

	public ContentSourceDynamicPropsInternal ResumeCrawl(int versionIn, string currentUser, int contentSource)
	{
		return SearchApi.ResumeCrawl(versionIn, currentUser, contentSource);
	}

	public ContentSourceDynamicPropsInternal StopCrawl(int versionIn, string currentUser, int contentSource)
	{
		return SearchApi.StopCrawl(versionIn, currentUser, contentSource);
	}

	public ContentSourceDynamicPropsInternal SetContentSourceProperty(int versionIn, int contentSource, string propertyName, object value)
	{
		return SearchApi.SetProperty(versionIn, contentSource, propertyName, value);
	}

	public object GetContentSourceProperty(int versionIn, int contentSource, string propertyName)
	{
		return SearchApi.GetProperty(versionIn, contentSource, propertyName);
	}

	public void InstallConnectionStrings(string gathererApplicationName)
	{
		SearchApi.InstallConnectionStrings(gathererApplicationName);
	}

	public void MountApp(string gathererApplicationName)
	{
		SearchApi.MountApp(gathererApplicationName);
	}

	public void DismountApp(string applicationName)
	{
		SearchApi.DismountApp(applicationName);
	}

	public bool IsMounted(string applicationName)
	{
		return SearchApi.IsMounted(applicationName);
	}

	public void RemoveApp(string applicationName, string indexLocation, bool force)
	{
		SearchApi.RemoveApp(applicationName, indexLocation, force);
	}

	public void DisableCrawlComponent(uint crawlComponentNumber)
	{
		SearchApi.DisableCrawlComponent(crawlComponentNumber);
	}

	public List<string> GetGathererApplications()
	{
		return SearchApi.GetGathererApplications();
	}

	public bool AddApp(ComponentRole role, bool isInReadyState, int id, string localStoragePath, bool master, Guid partitionGuid)
	{
		return SearchApi.AddApp(role, isInReadyState, id, localStoragePath, master, partitionGuid);
	}

	public int RemoveAllGathererApplications()
	{
		return SearchApi.RemoveAllGathererApplications();
	}

	public TriggerUpdate ValidateScheduleTrigger(int versionIn, byte[] trigger)
	{
		return SearchApi.ValidateScheduleTrigger(versionIn, trigger);
	}

	public int AddExtension(int versionIn, string currentUser, string ext)
	{
		return SearchApi.AddExtension(versionIn, currentUser, ext);
	}

	public int RemoveExtension(int versionIn, string currentUser, string ext)
	{
		return SearchApi.RemoveExtension(versionIn, currentUser, ext);
	}

	public int ClearExtensionList(int versionIn, string currentUser)
	{
		return SearchApi.ClearExtensionList(versionIn, currentUser);
	}

	public string[] GetExtensionList(int versionIn)
	{
		return SearchApi.GetExtensionList(versionIn);
	}

	public int SetIsExtensionIncludeList(int versionIn, bool isInclude)
	{
		return SearchApi.SetIsExtensionIncludeList(versionIn, isInclude);
	}

	public bool IsExtensionIncludeList(int versionIn)
	{
		return SearchApi.IsExtensionIncludeList(versionIn);
	}

	public string AddCrawlRule(int versionIn, string currentUser, bool isIncludeRule, string path)
	{
		return SearchApi.AddCrawlRule(versionIn, currentUser, isIncludeRule, path);
	}

	public string AddAdvancedCrawlRule(int versionIn, string currentUser, bool isIncludeRule, bool isAdvancedRegularExpression, string path)
	{
		return SearchApi.AddCrawlRule(versionIn, currentUser, isIncludeRule, isAdvancedRegularExpression, path);
	}

	public int RemoveCrawlRule(int versionIn, string currentUser, string path)
	{
		return SearchApi.RemoveCrawlRule(versionIn, currentUser, path);
	}

	public CrawlRuleInternal[] GetCrawlRuleList(int versionIn)
	{
		return SearchApi.GetCrawlRuleList(versionIn);
	}

	public string UpdateCrawlRule(int versionIn, string currentUser, string path, CrawlRuleInternal rule)
	{
		return SearchApi.UpdateCrawlRule(versionIn, currentUser, path, rule);
	}

	public int ActivateCrawlRule(int versionIn, string path)
	{
		return SearchApi.ActivateCrawlRule(versionIn, path);
	}

	public bool TestCrawlRule(int versionIn, string path, string url)
	{
		return SearchApi.TestCrawlRule(versionIn, path, url);
	}

	public string TestCrawlRules(int versionIn, string url)
	{
		return SearchApi.TestCrawlRules(versionIn, url);
	}

	public int SetCrawlRulePriority(int versionIn, string currentUser, string path, int currentPriority, int newPriority)
	{
		return SearchApi.SetCrawlRulePriority(versionIn, currentUser, path, currentPriority, newPriority);
	}

	public int SetCrawlRuleCredentials(int versionIn, string path, int authType, string authString1, string authString2)
	{
		return SearchApi.SetCrawlRuleCredentials(versionIn, path, authType, authString1, authString2);
	}

	public int SetCrawlRuleCredentials2(int versionIn, string currentUser, string path, int authType, string authString1, string authString2, string authString3, string authString4, DateTime lastModified)
	{
		return SearchApi.SetCrawlRuleCredentials2(versionIn, currentUser, path, authType, authString1, authString2, authString3, authString4, lastModified);
	}

	public SiteRestrictionInternal[] GetSiteRestrictionList(int versionIn)
	{
		return SearchApi.GetSiteRestrictionList(versionIn);
	}

	public string AddSiteRestriction(int versionIn, string name)
	{
		return SearchApi.AddSiteRestriction(versionIn, name);
	}

	public int RemoveSiteRestriction(int versionIn, string name)
	{
		return SearchApi.RemoveSiteRestriction(versionIn, name);
	}

	public string AddSitePath(int versionIn, string restrictionName, string path, string contentClass)
	{
		return SearchApi.AddSitePath(versionIn, restrictionName, path, contentClass);
	}

	public int RemoveSitePath(int versionIn, string restrictionName, string path)
	{
		return SearchApi.RemoveSitePath(versionIn, restrictionName, path);
	}

	public Microsoft.Office.Server.Search.Internal.Administration.ContentSourcesInternal GetContentSources(int versionIn)
	{
		return GetSearchApi().GetContentSources(versionIn);
	}

	public int AddContentSource(int versionIn, string currentUser, int type, SharePointCrawlBehavior wssCrawlStyle, string name)
	{
		return GetSearchApi().AddContentSource(versionIn, currentUser, type, wssCrawlStyle, name);
	}

	public int RemoveContentSource(int versionIn, string currentUser, int id)
	{
		return GetSearchApi().RemoveContentSource(versionIn, currentUser, id);
	}

	public CrawlMappingInternal[] GetCrawlMappings(int versionIn)
	{
		return SearchApi.GetCrawlMappings(versionIn);
	}

	public int AddCrawlMapping(int versionIn, string currentUser, string source, string target)
	{
		return SearchApi.AddCrawlMapping(versionIn, currentUser, source, target);
	}

	public int RemoveCrawlMapping(int versionIn, string currentUser, string source)
	{
		return SearchApi.RemoveCrawlMapping(versionIn, currentUser, source);
	}

	public string[] ListKnownLotusNotesDatabases(string serverName)
	{
		return SearchApi.ListKnownLotusNotesDatabases(serverName);
	}

	public string GetConnectorProperty(string name)
	{
		return SearchApi.GetConnectorProperty(name);
	}

	public void SetConnectorProperty(string name, string value)
	{
		SearchApi.SetConnectorProperty(name, value);
	}

	void Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.ProvisionLocal(SPServiceInstance serviceInstance)
	{
		ProvisionLocal(serviceInstance);
	}
}
