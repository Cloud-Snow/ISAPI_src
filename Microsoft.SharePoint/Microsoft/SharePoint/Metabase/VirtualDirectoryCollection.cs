namespace Microsoft.SharePoint.Metabase;

internal sealed class VirtualDirectoryCollection : MetabaseObjectCollection<VirtualDirectory>
{
	internal VirtualDirectoryCollection(MetabasePath containerPath)
		: base(containerPath, "IIsWebVirtualDir")
	{
	}
}
