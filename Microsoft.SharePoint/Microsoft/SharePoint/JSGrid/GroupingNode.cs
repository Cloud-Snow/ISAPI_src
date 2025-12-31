using System.Collections.Generic;
using System.Data;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class GroupingNode : HierarchyNode
{
	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public object DataVal { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IList`1" />.</returns>
	public IList<GroupBy> Criteria { get; set; }

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.JSGrid.GroupingNode" />.</returns>
	public GroupingNode Parent { get; set; }

	/// <param name="row"></param>
	/// <param name="dataVal"></param>
	/// <param name="criteria"></param>
	/// <param name="parent"></param>
	public GroupingNode(DataRow row, object dataVal, IList<GroupBy> criteria, GroupingNode parent)
		: base(row)
	{
		DataVal = dataVal;
		Criteria = criteria;
		Parent = parent;
		parent?.AddChild(this);
	}
}
