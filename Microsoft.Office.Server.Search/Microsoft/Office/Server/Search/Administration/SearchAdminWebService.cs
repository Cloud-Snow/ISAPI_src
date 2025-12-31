using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("002D0E91-FB01-4e52-B902-9D27160D7E7F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SearchAdminWebService : SPIisWebService
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebService_TypeName_Text);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebService_Description_Text);

	public override bool SystemService => true;

	public SearchAdminWebService()
	{
	}

	internal SearchAdminWebService(string name, SPFarm farm)
		: base(farm)
	{
		Update(ensure: true);
	}

	internal static void EnsureApplication(SearchServiceApplication searchApp, SPIisWebServiceApplicationPool applicationPool)
	{
		SPFarm farm = searchApp.Farm;
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService value = farm.Services.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebService>();
		if (value == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceNotFound));
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication searchAdminWebServiceApplication = value.Applications.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication>(searchApp.Id.ToString());
		if (searchAdminWebServiceApplication == null)
		{
			ULS.SendTraceTag(1684695349u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Creating SearchAdminWebServiceApplication for search application {0}.", searchApp.Name);
			searchAdminWebServiceApplication = new Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication(searchApp.Id.ToString(), value, applicationPool);
			searchAdminWebServiceApplication.Update();
		}
		searchAdminWebServiceApplication.EnsureProvisioned();
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication GetApplication(SearchServiceApplication searchApp)
	{
		SPFarm farm = searchApp.Farm;
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService value = farm.Services.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebService>();
		if (value == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceNotFound));
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication value2 = value.Applications.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication>(searchApp.Id.ToString());
		if (value2 == null)
		{
			string message = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceApplicationNotFound), new object[1] { searchApp.DisplayName });
			throw new InvalidOperationException(message);
		}
		return value2;
	}

	internal static void DeleteApplication(SearchServiceApplication searchApp)
	{
		SPFarm farm = searchApp.Farm;
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService value = farm.Services.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebService>();
		if (value == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceNotFound));
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication value2 = value.Applications.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication>(searchApp.Id.ToString());
		if (value2 != null)
		{
			ULS.SendTraceTag(1684695351u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Deleting SearchAdminWebServiceApplication associated with search application {0}.", searchApp.Name);
			value2.Unprovision();
			value2.Delete(force: true);
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService GetApplicationProxy(SearchServiceApplication searchApp, SPServer server)
	{
		SPFarm farm = searchApp.Farm;
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService value = farm.Services.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebService>();
		if (value == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceNotFound));
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication value2 = value.Applications.GetValue<Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication>(searchApp.Id.ToString());
		if (value2 == null)
		{
			string message = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceApplicationNotFound), new object[1] { searchApp.DisplayName });
			throw new InvalidOperationException(message);
		}
		return value2.GetProxy(server);
	}
}
