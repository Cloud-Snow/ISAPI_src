using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal static class SearchApiFactory
{
	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SPServer server)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(server);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(server);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SPServer server, SearchServiceApplication application)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(server, application);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(server, application);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SearchServiceApplication application)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(application);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(application);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(applicationName);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(applicationName);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName, string databaseConnectionString)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(applicationName, databaseConnectionString);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(applicationName, databaseConnectionString);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName, string databaseConnectionString, bool native)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext)
		{
			return Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.CreateSearchConfigWizardSearchApi(applicationName, databaseConnectionString, native);
		}
		return Microsoft.Office.Server.Search.Administration.SearchApi.CreateSearchApi(applicationName, databaseConnectionString, native);
	}
}
