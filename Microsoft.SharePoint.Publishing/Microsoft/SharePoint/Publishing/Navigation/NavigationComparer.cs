using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Implements the generic IComparer interface that can sort <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> objects for a given locale by title or date, and by ascending or descending order.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class NavigationComparer : IComparer<PortalSiteMapNode>
{
	private OrderingMethod ordering;

	private AutomaticSortingMethod method;

	private bool ascending;

	private int lcid;

	/// <summary>Constructs a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.NavigationComparer" /> object.</summary>
	/// <param name="ordering">One of the <see cref="T:Microsoft.SharePoint.Publishing.OrderingMethod" /> enumeration values.</param>
	/// <param name="method">One of the <see cref="T:Microsoft.SharePoint.Publishing.AutomaticSortingMethod" /> enumeration values that specify which property to use when automatically sorting navigation items.</param>
	/// <param name="ascending">true to sort in ascending order; otherwise, false.</param>
	/// <param name="lcid">A 32-bit signed integer representing the locale identifier (ID).</param>
	public NavigationComparer(OrderingMethod ordering, AutomaticSortingMethod method, bool ascending, int lcid)
	{
		this.ordering = ordering;
		this.method = method;
		this.ascending = ascending;
		this.lcid = lcid;
	}

	/// <summary>Sorts the specified list using the specified configuration.</summary>
	/// <param name="nodes">The list of <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> objects to be sorted.</param>
	public void SortNavigationNodes(List<PortalSiteMapNode> nodes)
	{
		if (nodes == null || ordering == OrderingMethod.Manual)
		{
			return;
		}
		List<PortalSiteMapNode> list = new List<PortalSiteMapNode>();
		if (ordering == OrderingMethod.Automatic)
		{
			nodes.Sort(this);
		}
		foreach (PortalSiteMapNode node in nodes)
		{
			if (node != null && node.Type == NodeTypes.Page)
			{
				list.Add(node);
			}
		}
		if (ordering == OrderingMethod.ManualWithAutomaticPageSorting)
		{
			list.Sort(this);
		}
		foreach (PortalSiteMapNode item in list)
		{
			nodes.Remove(item);
			nodes.Add(item);
		}
	}

	/// <summary>Compares two <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> objects in accordance with the IComparer interface, based on the configuration.</summary>
	/// <param name="x">The first <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> to compare.</param>
	/// <param name="y">The second <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> to compare.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public int Compare(PortalSiteMapNode x, PortalSiteMapNode y)
	{
		int num = CompareProperties(x, y);
		if (!ascending)
		{
			num = checked(-num);
		}
		return num;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code..</summary>
	/// <param name="x">The first <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> to compare.</param>
	/// <param name="y">The second <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> to compare.</param>
	public int CompareProperties(PortalSiteMapNode x, PortalSiteMapNode y)
	{
		return method switch
		{
			AutomaticSortingMethod.Title => CompareTitles(x, y, lcid), 
			AutomaticSortingMethod.CreatedDate => CompareCreatedDates(x, y, lcid), 
			AutomaticSortingMethod.LastModifiedDate => CompareModifiedDates(x, y, lcid), 
			_ => 0, 
		};
	}

	private static int CompareTitles(PortalSiteMapNode x, PortalSiteMapNode y, int lcid)
	{
		return string.Compare(x.Title, y.Title, ignoreCase: true, CultureInfo.GetCultureInfo(lcid));
	}

	private static int CompareCreatedDates(PortalSiteMapNode x, PortalSiteMapNode y, int lcid)
	{
		int num = DateTime.Compare(x.CreatedDate, y.CreatedDate);
		if (num == 0)
		{
			num = CompareTitles(x, y, lcid);
		}
		return num;
	}

	private static int CompareModifiedDates(PortalSiteMapNode x, PortalSiteMapNode y, int lcid)
	{
		int num = DateTime.Compare(x.LastModifiedDate, y.LastModifiedDate);
		if (num == 0)
		{
			num = CompareTitles(x, y, lcid);
		}
		return num;
	}
}
