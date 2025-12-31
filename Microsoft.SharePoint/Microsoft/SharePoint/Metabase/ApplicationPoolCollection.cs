namespace Microsoft.SharePoint.Metabase;

internal sealed class ApplicationPoolCollection : MetabaseObjectCollection<ApplicationPool>
{
	internal ApplicationPoolCollection(MetabasePath containerPath)
		: base(containerPath, "IIsApplicationPool")
	{
	}
}
