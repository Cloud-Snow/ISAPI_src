using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.WebControls;

internal class RenderableSocialDistance : Microsoft.Office.Server.Search.WebControls.RenderableRankingFeature
{
	protected Microsoft.Office.Server.Search.Administration.SocialDistance Feature => (Microsoft.Office.Server.Search.Administration.SocialDistance)_rankingFeature;

	public RenderableSocialDistance(Microsoft.Office.Server.Search.Administration.SocialDistance sdRankingFeature)
		: base(sdRankingFeature)
	{
	}

	public override void CreateDocPropsControls(Table tbl)
	{
		TableRow tableRow = new TableRow();
		tbl.Rows.Add(tableRow);
		TableCell tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl("SocialDistance"));
		tableCell.CssClass = "q";
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(Feature.Value.ToString()));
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
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(new LiteralControl(string.Empty));
		CreateHNControls(tableRow);
	}
}
