using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.WebControls;

internal class RenderableDynamicFeature : Microsoft.Office.Server.Search.WebControls.RenderableRankingFeature
{
	protected Microsoft.Office.Server.Search.Administration.Dynamic Feature => (Microsoft.Office.Server.Search.Administration.Dynamic)_rankingFeature;

	public RenderableDynamicFeature(Microsoft.Office.Server.Search.Administration.Dynamic dynamicFeature)
		: base(dynamicFeature)
	{
	}

	public override void CreateDocPropsControls(Table tbl)
	{
		TableRow tableRow = new TableRow();
		tbl.Rows.Add(tableRow);
		TableCell tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl("Dynamic"));
		tableCell.CssClass = "q";
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(Feature.Property.Name));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(Feature.Val.ToString()));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(Feature.ValT.ToString()));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(Feature.ValN.ToString()));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		CreateHNControls(tableRow);
	}
}
