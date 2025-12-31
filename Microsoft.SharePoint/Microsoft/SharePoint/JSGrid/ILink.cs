namespace Microsoft.SharePoint.JSGrid;

public interface ILink
{
	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	object Key { get; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.LinkType" />.</returns>
	LinkType Type { get; }
}
