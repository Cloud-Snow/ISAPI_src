namespace Microsoft.Office.Server.Search.Administration;

internal sealed class OSSCrawlGathererApplication : Microsoft.Office.Server.Search.Administration.GathererApplication
{
	private bool master;

	internal bool Master => master;

	internal OSSCrawlGathererApplication(SearchServiceInstance searchServiceInstance, SearchServiceApplication searchApplication, int componentID, string localStoragePath, bool master)
		: base(searchServiceInstance, searchApplication, ComponentRole.Crawl, componentID, localStoragePath, "WSS_WPG", "WSS_ADMIN_WPG")
	{
		this.master = master;
		base.PrimaryGathererProject = new Microsoft.Office.Server.Search.Administration.OSSPrimaryGathererProject(this, isIndex: true);
	}

	internal override bool Provision()
	{
		bool result = base.Provision();
		base.IsDirty = false;
		return result;
	}

	protected override void ProvisionPlugins()
	{
	}

	protected override void ProvisionGathererProjects()
	{
	}

	protected override string MakeName()
	{
		return Microsoft.Office.Server.Search.Administration.SearchApi.MakeCrawlComponentName(base.SearchApplication, base.ComponentID);
	}
}
