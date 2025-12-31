namespace Microsoft.Office.Server.Search.Administration;

internal sealed class OSSExtendedConnectorGathererProject : Microsoft.Office.Server.Search.Administration.PrimaryGathererProject
{
	internal OSSExtendedConnectorGathererProject(Microsoft.Office.Server.Search.Administration.GathererApplication gathererApplication)
		: base("Portal_Content", gathererApplication, isIndex: true)
	{
	}

	protected override void ProvisionPlugins()
	{
	}

	protected override void ProvisionActivePlugins()
	{
	}
}
