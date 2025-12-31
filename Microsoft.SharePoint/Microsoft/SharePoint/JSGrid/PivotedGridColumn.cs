using System.Collections.Generic;
using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("ColumnKey = {ColumnKey}, Name = {Name}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PivotedGridColumn : BaseGridColumn
{
	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public override IEnumerable<string> FieldKeys { get; set; }

	public PivotedGridColumn()
	{
	}
}
