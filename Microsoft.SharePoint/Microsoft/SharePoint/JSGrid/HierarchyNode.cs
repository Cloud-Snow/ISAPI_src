using System.Collections.Generic;
using System.Data;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HierarchyNode
{
	/// <returns>Returns <see cref="T:System.Collections.Generic.List`1" />.</returns>
	public List<HierarchyNode> Children { get; set; }

	/// <returns>Returns <see cref="T:System.Data.DataRow" />.</returns>
	public DataRow Row { get; set; }

	/// <param name="row"></param>
	public HierarchyNode(DataRow row)
	{
		Row = row;
	}

	/// <param name="child"></param>
	public void AddChild(HierarchyNode child)
	{
		if (Children == null)
		{
			Children = new List<HierarchyNode>();
		}
		Children.Add(child);
	}
}
