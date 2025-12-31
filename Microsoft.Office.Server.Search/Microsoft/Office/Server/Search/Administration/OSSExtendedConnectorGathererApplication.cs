namespace Microsoft.Office.Server.Search.Administration;

internal sealed class OSSExtendedConnectorGathererApplication : Microsoft.Office.Server.Search.Administration.GathererApplication
{
	internal OSSExtendedConnectorGathererApplication(SearchServiceInstance serviceInstance, SearchServiceApplication application, string localStoragePath)
		: base(serviceInstance, application, ComponentRole.Admin, 0, localStoragePath, "WSS_WPG", "WSS_ADMIN_WPG")
	{
		base.PrimaryGathererProject = new Microsoft.Office.Server.Search.Administration.OSSExtendedConnectorGathererProject(this);
	}

	internal override bool Provision()
	{
		bool result = base.Provision();
		if (base.IsDirty)
		{
			base.IsDirty = false;
		}
		return result;
	}

	protected override void ProvisionPlugins()
	{
	}

	protected override string MakeName()
	{
		return Microsoft.Office.Server.Search.Administration.SearchApi.MakeAdminComponentName(base.SearchApplication);
	}
}
