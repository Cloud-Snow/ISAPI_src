namespace Microsoft.Office.Server.Metabase;

internal sealed class WebService : MetabaseObject
{
	public ApplicationPoolCollection ApplicationPools => new ApplicationPoolCollection(new MetabasePath(MetabasePath, "AppPools"));

	public WebSiteCollection WebSites => new WebSiteCollection(MetabasePath);

	public WebService()
	{
	}

	public WebService(MetabasePath path)
		: base(path)
	{
	}
}
