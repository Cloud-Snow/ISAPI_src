using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("ColumnKey = {ColumnKey}, Name = {Name}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class GridColumn : BaseGridColumn
{
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FieldKey
	{
		get
		{
			return base.ColumnKey;
		}
		set
		{
			base.ColumnKey = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsVisible { get; set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsHidable { get; set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsResizable { get; set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsSortable { get; set; }

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool IsAutoFilterable { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public override IEnumerable<string> FieldKeys
	{
		get
		{
			return new string[1] { FieldKey };
		}
		set
		{
			if (value != null)
			{
				if (value.Skip(1).Any())
				{
					throw new ArgumentException("Grid Columns can only have one field key");
				}
				FieldKey = value.First();
			}
			else
			{
				FieldKey = null;
			}
		}
	}

	public GridColumn()
	{
		IsVisible = (IsHidable = (IsResizable = (IsSortable = (IsAutoFilterable = true))));
	}
}
