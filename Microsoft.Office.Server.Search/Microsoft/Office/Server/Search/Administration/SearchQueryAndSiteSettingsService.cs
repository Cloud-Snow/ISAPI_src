using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("8EF0BBB1-66E7-4540-9EAB-F9E4427759EA")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchQueryAndSiteSettingsService : SPIisWebService, IServiceAdministration
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_TypeName);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_Description);

	public override bool Required => true;

	public SearchQueryAndSiteSettingsService()
	{
	}

	internal SearchQueryAndSiteSettingsService(string name, SPFarm farm)
		: base(farm)
	{
	}

	public override SPAdministrationLink GetCreateApplicationLink(Type serviceApplicationType)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			return null;
		}
		return new SPAdministrationLink("/_admin/search/TopologyAppSettings.aspx");
	}

	public Type[] GetApplicationTypes()
	{
		return new Type[1] { typeof(SearchServiceApplication) };
	}

	internal SPIisWebServiceApplicationPool GetApplicationPool(string applicationPoolName)
	{
		return EnsureApplicationPool(applicationPoolName);
	}

	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(SearchServiceApplication))
		{
			throw new NotSupportedException();
		}
		return new SPPersistedTypeDescription(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_DefaultAppName_Title), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_DefaultAppName_Desc));
	}

	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (provisioningContext == null)
		{
			throw new ArgumentNullException("provisioningContext");
		}
		if (serviceApplicationType != typeof(SearchServiceApplication))
		{
			throw new NotSupportedException();
		}
		SPProcessIdentity processIdentity = SearchService.Service.ProcessIdentity;
		if (processIdentity.Username != provisioningContext.ApplicationProcessAccount.LookupName())
		{
			processIdentity.ProcessAccount = provisioningContext.ApplicationProcessAccount;
			processIdentity.Update();
		}
		SearchRuntimeService searchRuntimeService = SPFarm.Local.Services.OfType<SearchRuntimeService>().FirstOrDefault();
		if (searchRuntimeService != null && searchRuntimeService.ProcessIdentity.Username != provisioningContext.ApplicationProcessAccount.LookupName())
		{
			searchRuntimeService.ProcessIdentity.ProcessAccount = provisioningContext.ApplicationProcessAccount;
			searchRuntimeService.ProcessIdentity.Update();
			searchRuntimeService.ProcessIdentity.Deploy();
		}
		Microsoft.Office.Server.Search.Administration.SearchConfigWizard farmSearchConfigWizard = Microsoft.Office.Server.Search.Administration.SearchConfigWizard.FarmSearchConfigWizard;
		farmSearchConfigWizard.NewSSAName = name;
		farmSearchConfigWizard.SearchManagerWebServiceApplicationPool = provisioningContext.IisWebServiceApplicationPool;
		farmSearchConfigWizard.SearchAdminWebServiceApplicationPool = provisioningContext.IisWebServiceApplicationPool;
		farmSearchConfigWizard.UpdateContext();
		Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.Create(farmSearchConfigWizard).WaitForSharepointJob();
		farmSearchConfigWizard.RefreshContext();
		if (farmSearchConfigWizard.TimerJobExitStatus == Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Pass)
		{
			return SearchServiceApplication.GetApplicationByName(name);
		}
		throw new Exception(farmSearchConfigWizard.TimerJobFailureMessage);
	}

	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplication == null)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (serviceApplication.GetType() != typeof(SearchServiceApplication))
		{
			throw new NotSupportedException();
		}
		return SearchService.Service.CreateProxy(name, serviceApplication as SearchServiceApplication);
	}
}
