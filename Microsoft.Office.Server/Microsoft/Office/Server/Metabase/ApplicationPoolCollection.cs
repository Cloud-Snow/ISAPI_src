namespace Microsoft.Office.Server.Metabase;

internal sealed class ApplicationPoolCollection : MetabaseObjectCollection<ApplicationPool>
{
	internal ApplicationPoolCollection(MetabasePath containerPath)
		: base(containerPath, "IIsApplicationPool")
	{
	}
}
