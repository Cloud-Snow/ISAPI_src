namespace Microsoft.Office.Server.Search.Administration;

internal sealed class OSSIndexGathererApplication : Microsoft.Office.Server.Search.Administration.GathererApplication
{
	internal OSSIndexGathererApplication(SearchServiceInstance searchServiceInstance, SearchServiceApplication searchApplication, string localStoragePath, bool cloudIndex)
		: base(searchServiceInstance, searchApplication, ComponentRole.Admin, 0, localStoragePath, "WSS_WPG", "WSS_ADMIN_WPG")
	{
		base.PrimaryGathererProject = new Microsoft.Office.Server.Search.Administration.OSSPrimaryGathererProject(this, isIndex: true);
		base.CloudIndex = cloudIndex;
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
		base.ProvisionPlugins();
		EnsurePlugin(base.AzurePluginProgId);
		if (!base.CloudIndex)
		{
			EnsurePlugin(base.ContentPluginProgId);
		}
	}

	protected override void ProvisionGathererProjects()
	{
		base.ProvisionGathererProjects();
	}

	protected override void ProvisionProtocols()
	{
		_ = base.ApplicationObject.ApplicationProtocols;
	}

	protected override string MakeName()
	{
		return Microsoft.Office.Server.Search.Administration.SearchApi.MakeAdminComponentName(base.SearchApplication);
	}
}
