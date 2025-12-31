using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Extended.Administration.Common;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal sealed class CrawledPropertyComparer : IComparer<CrawledProperty>
{
	private List<Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort> listComparer;

	internal CrawledPropertyComparer(List<Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort> listSort)
	{
		listComparer = listSort;
	}

	public int Compare(CrawledProperty x, CrawledProperty y)
	{
		int num = 0;
		if (listComparer.Count == 0)
		{
			return num;
		}
		foreach (Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort item in listComparer)
		{
			if (item.SortDirection == Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Descending)
			{
				CrawledProperty crawledProperty = x;
				x = y;
				y = crawledProperty;
			}
			string text;
			num = (((text = item.SortColumn.ToUpperInvariant()) != null && text == "CRAWLEDPROPERTYNAME") ? x.CrawledPropertyName.CompareTo(y.CrawledPropertyName) : 0);
			if (num != 0)
			{
				break;
			}
		}
		return num;
	}
}
