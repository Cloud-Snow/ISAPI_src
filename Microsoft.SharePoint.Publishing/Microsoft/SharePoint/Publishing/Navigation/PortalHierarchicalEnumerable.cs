using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents the IHierarchicalEnumerable implementation used by the PortalSiteMapDataSource class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalHierarchicalEnumerable : IHierarchicalEnumerable, IEnumerable
{
	private PortalSiteMapDataSource owner;

	private PortalHierarchyData parent;

	private IHierarchicalEnumerable inner;

	private List<PortalHierarchyData> trimmed;

	/// <summary>Initializes a new instance of the PortalHierarchicalEnumerable object.</summary>
	/// <param name="owner">The PortalSiteMapDataSource that owns PortalHierarchicalEnumerable object.</param>
	/// <param name="parent">The parent PortalHierarchyData of this PortalHierarchicalEnumerable object.</param>
	/// <param name="inner">The inner IHierarchicalEnumerable object.</param>
	public PortalHierarchicalEnumerable(PortalSiteMapDataSource owner, PortalHierarchyData parent, IHierarchicalEnumerable inner)
	{
		this.owner = owner;
		this.parent = parent;
		this.inner = inner;
	}

	/// <summary>Returns an enumerator that can be used to iterate the PortalHierarchicalEnumerable object.</summary>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (trimmed == null)
		{
			if (inner == null)
			{
				inner = parent.PortalSiteMapNode.ChildNodes;
			}
			trimmed = new List<PortalHierarchyData>();
			if (inner == null)
			{
				inner = parent.PortalSiteMapNode.ChildNodes;
			}
			PortalHierarchyData portalHierarchyData = null;
			foreach (PortalSiteMapNode item in inner)
			{
				portalHierarchyData = new PortalHierarchyData(owner, parent, item);
				owner.TrimNode(portalHierarchyData);
				if (portalHierarchyData.ShowNode)
				{
					trimmed.Add(portalHierarchyData);
				}
				else
				{
					if (!((IHierarchyData)portalHierarchyData).HasChildren)
					{
						continue;
					}
					IEnumerator enumerator2 = ((IHierarchyData)portalHierarchyData).GetChildren().GetEnumerator();
					while (enumerator2.MoveNext())
					{
						portalHierarchyData = (PortalHierarchyData)enumerator2.Current;
						if (portalHierarchyData.ShowNode)
						{
							trimmed.Add(portalHierarchyData);
						}
					}
				}
			}
		}
		return trimmed.GetEnumerator();
	}

	/// <summary>Returns a hierarchical data item for the specified enumerated item.</summary>
	/// <param name="enumeratedItem">An object representing the item on which to return the hierarchical data.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	IHierarchyData IHierarchicalEnumerable.GetHierarchyData(object enumeratedItem)
	{
		return (IHierarchyData)enumeratedItem;
	}
}
