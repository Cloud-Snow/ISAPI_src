using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SliceUpdate
{
	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public IEnumerable<GridField> GridFields { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public IEnumerable<PivotedGridColumn> PivotedColumns { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public IEnumerable<GridColumn> GridColumns { get; set; }

	public Func<string, string> GetAfterColumnKey { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IDictionary`2" />.</returns>
	public IDictionary<object, IDictionary<string, object>> NewValues { get; set; }

	public SliceUpdate()
	{
	}
}
