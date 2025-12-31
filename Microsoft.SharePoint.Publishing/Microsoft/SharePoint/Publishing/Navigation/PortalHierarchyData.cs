using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents the IHierachyData implementation used by <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSource" /> class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalHierarchyData : IHierarchyData, INavigateUIData
{
	private PortalSiteMapDataSource owner;

	private PortalHierarchyData parent;

	private PortalSiteMapNode inner;

	private PortalHierarchicalEnumerable children;

	private bool showNode = true;

	private bool showChildren = true;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> that this object wraps.</summary>
	/// <returns>An object that represents the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> that this object wraps.</returns>
	public PortalSiteMapNode PortalSiteMapNode => inner;

	/// <summary>Gets or sets whether to return the node that this object wraps.</summary>
	/// <returns>True to return the node; otherwise, False.</returns>
	public bool ShowNode
	{
		get
		{
			return showNode;
		}
		set
		{
			showNode = value;
		}
	}

	/// <summary>Gets or sets whether to return the child objects of the node that this object wraps.</summary>
	/// <returns>True to return the child objects; otherwise, False.</returns>
	public bool ShowChildren
	{
		get
		{
			return showChildren;
		}
		set
		{
			showChildren = value;
		}
	}

	/// <summary>Gets a value that indicates whether the current <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object has any child nodes.</summary>
	/// <returns>True if the node has children; otherwise, False.</returns>
	bool IHierarchyData.HasChildren
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (!showChildren)
			{
				return false;
			}
			return ((IHierarchyData)inner).HasChildren;
		}
	}

	/// <summary>Gets the hierarchical data item.</summary>
	/// <returns>An object that represents the data item.</returns>
	object IHierarchyData.Item
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ((IHierarchyData)inner).Item;
		}
	}

	/// <summary>Gets the path of the hierarchical data item.</summary>
	/// <returns>A string that represents the path of the hierarchical data item.</returns>
	string IHierarchyData.Path
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ((IHierarchyData)inner).Path;
		}
	}

	/// <summary>Gets a string that represents the type name of the hierarchical data item.</summary>
	/// <returns>A string that represents the type name of the hierarchical data item.</returns>
	string IHierarchyData.Type
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ((IHierarchyData)inner).Type;
		}
	}

	/// <summary>Gets the name of the site map node.</summary>
	/// <returns>A string that contains the name of the site map node.</returns>
	string INavigateUIData.Name
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return inner.Title;
		}
	}

	/// <summary>Gets the description of the site map node.</summary>
	/// <returns>A string that contains the description of the site map node.</returns>
	string INavigateUIData.Description
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return inner.Description;
		}
	}

	/// <summary>Gets the Url of the site map node.</summary>
	/// <returns>A string that contains the Url of the site map node.</returns>
	string INavigateUIData.NavigateUrl
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return inner.Url;
		}
	}

	/// <summary>Gets the value of the site map node.</summary>
	/// <returns>A string that contains the value of the site map node.</returns>
	string INavigateUIData.Value
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return inner.Title;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalHierarchyData" /> object.</summary>
	/// <param name="owner">The <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSource" /> that owns this object.</param>
	/// <param name="parent">Parent <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalHierarchyData" /> object.</param>
	/// <param name="inner">The <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> that this object wraps.</param>
	public PortalHierarchyData(PortalSiteMapDataSource owner, PortalHierarchyData parent, PortalSiteMapNode inner)
	{
		this.owner = owner;
		this.parent = parent;
		this.inner = inner;
	}

	/// <summary>Retrieves the hierarchical child data items of the current item.</summary>
	/// <returns>An enumerator that can be used to cycle through the child data items.</returns>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	IHierarchicalEnumerable IHierarchyData.GetChildren()
	{
		if (children == null)
		{
			children = new PortalHierarchicalEnumerable(owner, this, null);
		}
		return children;
	}

	/// <summary>Retrieves the hierarchical parent of the current item.</summary>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	IHierarchyData IHierarchyData.GetParent()
	{
		return parent;
	}
}
