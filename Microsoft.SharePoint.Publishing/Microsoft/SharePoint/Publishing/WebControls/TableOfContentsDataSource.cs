using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>A LevelHierarchyDataSource that is used to gather data for the TableOfContentsWebPart.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TableOfContentsDataSource : BaseTableOfContentsDataSource
{
	private TableOfContentsDataSourceView view;

	private new TableOfContentsDataSourceView TocView => GetHierarchicalView(null) as TableOfContentsDataSourceView;

	/// <summary>Determines whether to include pages that are hidden from navigation.</summary>
	public bool IncludeHiddenPages
	{
		get
		{
			return TocView.IncludeHiddenPages;
		}
		set
		{
			TocView.IncludeHiddenPages = value;
		}
	}

	/// <summary>Determines whether to include sites that are hidden from navigation.</summary>
	public bool IncludeHiddenWebs
	{
		get
		{
			return TocView.IncludeHiddenWebs;
		}
		set
		{
			TocView.IncludeHiddenWebs = value;
		}
	}

	/// <summary>Determines whether to show pages.</summary>
	public bool ShowPages
	{
		get
		{
			return TocView.ShowPages;
		}
		set
		{
			TocView.ShowPages = value;
		}
	}

	/// <summary>Determines a sort order for the sites.</summary>
	public TableOfContentsWebPart.NavigationSortOption SortWebsBy
	{
		get
		{
			return TocView.SortWebsBy;
		}
		set
		{
			TocView.SortWebsBy = value;
		}
	}

	/// <summary>Determines a sort direction for the site sort order.</summary>
	public TableOfContentsWebPart.SortDirection SortWebsByDirection
	{
		get
		{
			return TocView.SortWebsByDirection;
		}
		set
		{
			TocView.SortWebsByDirection = value;
		}
	}

	/// <summary>Determines a sort order for the pages.</summary>
	public TableOfContentsWebPart.NavigationSortOption SortPagesBy
	{
		get
		{
			return TocView.SortPagesBy;
		}
		set
		{
			TocView.SortPagesBy = value;
		}
	}

	/// <summary>Determines a sort direction for the page sort order.</summary>
	public TableOfContentsWebPart.SortDirection SortPagesByDirection
	{
		get
		{
			return TocView.SortPagesByDirection;
		}
		set
		{
			TocView.SortPagesByDirection = value;
		}
	}

	public TableOfContentsDataSource(PortalSiteMapProvider provider)
		: base(provider)
	{
	}

	/// <summary>Creates an instance of TableOfContentsDataSource class.</summary>
	public TableOfContentsDataSource()
		: base(PortalSiteMapProvider.CurrentNavSiteMapProvider)
	{
	}

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.HierarchicalDataSourceView" />
	/// .</returns>
	/// <param name="viewPath"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override HierarchicalDataSourceView GetHierarchicalView(string viewPath)
	{
		return view ?? (view = new TableOfContentsDataSourceView((PortalSiteMapProvider)base.Provider));
	}
}
