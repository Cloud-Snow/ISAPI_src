namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class SortDirection
{
	public static readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection Ascending = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection("ascending");

	public static readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection Descending = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection("descending");

	private readonly string value;

	private SortDirection(string value)
	{
		this.value = value;
	}

	public override string ToString()
	{
		return value;
	}
}
