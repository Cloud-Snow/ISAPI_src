using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("0F45208E-2E17-48ce-9AA5-7405C9B9FA0F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SupportedServiceApplication("CB8C8742-2CDB-4b06-A6FB-A6775307CC37", "1.0.0.0", typeof(SearchServiceApplicationProxy))]
public sealed class SearchQueryAndSiteSettingsServiceProxy : SPIisWebServiceProxy, IServiceProxyAdministration
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_SearchServiceProxy_Type_Text);

	public SearchQueryAndSiteSettingsServiceProxy()
	{
	}

	public SearchQueryAndSiteSettingsServiceProxy(string name, SPFarm farm)
		: base(farm)
	{
	}

	public Type[] GetProxyTypes()
	{
		return new Type[1] { typeof(SearchServiceApplicationProxy) };
	}

	public SPPersistedTypeDescription GetProxyTypeDescription(Type serviceApplicationProxyType)
	{
		if (serviceApplicationProxyType == typeof(SearchServiceApplicationProxy))
		{
			return new SPPersistedTypeDescription(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SearchServiceApplicationProxyTitle), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SearchServiceApplicationProxyDescription));
		}
		throw new NotSupportedException();
	}

	public SPServiceApplicationProxy CreateProxy(Type serviceApplicationProxyType, string name, Uri serviceApplicationUri, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplicationProxyType == typeof(SearchServiceApplicationProxy))
		{
			SearchQueryAndSiteSettingsServiceProxy serviceProxy = (SearchQueryAndSiteSettingsServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(SearchQueryAndSiteSettingsServiceProxy));
			return new SearchServiceApplicationProxy(name, serviceProxy, serviceApplicationUri);
		}
		throw new NotSupportedException();
	}
}
