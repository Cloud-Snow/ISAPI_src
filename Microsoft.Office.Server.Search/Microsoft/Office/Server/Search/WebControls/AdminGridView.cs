using System.Collections;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AdminGridView : SPGridView
{
	private string _emptyDataText;

	public new string EmptyDataText
	{
		get
		{
			return _emptyDataText;
		}
		set
		{
			_emptyDataText = value;
		}
	}

	protected override int CreateChildControls(IEnumerable dataSource, bool dataBinding)
	{
		int num = base.CreateChildControls(dataSource, dataBinding);
		if (num == 0)
		{
			base.Controls.Clear();
			Table table = new Table();
			table.Width = Unit.Percentage(100.0);
			table.ID = ID;
			GridViewRow gridViewRow = CreateRow(-1, -1, DataControlRowType.Header, DataControlRowState.Normal);
			gridViewRow.CssClass = "ms-vh2-nofilter-notextalign ms-vh2-gridview";
			table.CellSpacing = 0;
			gridViewRow.HorizontalAlign = HorizontalAlign.Left;
			DataControlField[] array = new DataControlField[Columns.Count];
			Columns.CopyTo(array, 0);
			InitializeRow(gridViewRow, array);
			table.Rows.Add(gridViewRow);
			gridViewRow = new GridViewRow(-1, -1, DataControlRowType.DataRow, DataControlRowState.Normal);
			TableCell tableCell = new TableCell();
			tableCell.ColumnSpan = Columns.Count;
			tableCell.Width = Unit.Percentage(100.0);
			tableCell.CssClass = "ms-descriptiontext";
			tableCell.Controls.Add(new LiteralControl(_emptyDataText));
			gridViewRow.Cells.Add(tableCell);
			table.Rows.Add(gridViewRow);
			Controls.Add(table);
			base.EmptyDataText = "";
		}
		return num;
	}

	public AdminGridView()
	{
	}
}
