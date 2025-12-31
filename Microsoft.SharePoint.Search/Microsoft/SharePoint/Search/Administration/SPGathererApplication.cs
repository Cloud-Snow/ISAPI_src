namespace Microsoft.SharePoint.Search.Administration;

internal sealed class SPGathererApplication : GathererApplication
{
	internal SPGathererApplication(SPSearchServiceInstance searchApplication)
		: base(searchApplication, searchApplication, ComponentRole.Admin, 0, string.Empty, "WSS_WPG", "WSS_ADMIN_WPG")
	{
		base.PrimaryGathererProject = new SPPrimaryGathererProject(this);
	}

	protected override void ProvisionPlugins()
	{
		base.ProvisionPlugins();
	}
}
