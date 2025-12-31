using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InputFormWorkbookUrl : Control, INamingContainer
{
	private AssetUrlSelector workbookUrlPicker;

	private Table workbookUrlControlTable;

	public string WorkBookUrl
	{
		get
		{
			EnsureChildControls();
			return workbookUrlPicker.AssetUrl;
		}
		set
		{
			EnsureChildControls();
			workbookUrlPicker.AssetUrl = value;
		}
	}

	public string WorkbookTextBoxClientId
	{
		get
		{
			EnsureChildControls();
			return workbookUrlPicker.PrimaryInputControl.ClientID;
		}
	}

	protected override void CreateChildControls()
	{
		Panel panel = new Panel();
		panel.Style.Add(HtmlTextWriterStyle.PaddingBottom, "5px");
		workbookUrlPicker = new AssetUrlSelector();
		workbookUrlPicker.ButtonType = ButtonType.Image;
		workbookUrlPicker.CssClass = "ms-authoringcontrols";
		workbookUrlPicker.AutoPostBack = false;
		workbookUrlPicker.DisplayLookInSection = false;
		workbookUrlPicker.Width = new Unit(250.0, UnitType.Pixel);
		workbookUrlPicker.ID = "ListUrlTextBox";
		string defaultOpenLocationUrl = DashboardHelper.FindReportsLibraryUrl();
		workbookUrlPicker.DefaultOpenLocationUrl = defaultOpenLocationUrl;
		workbookUrlPicker.DefaultToLastUsedLocation = false;
		panel.Controls.Add(workbookUrlPicker);
		panel.Controls.Add(new LiteralControl("<span class=\"required\" style=\"vertical-align:top\">&nbsp;*</span>"));
		workbookUrlControlTable = new Table();
		workbookUrlControlTable.CssClass = "ms-authoringcontrols";
		workbookUrlControlTable.Attributes.Add("width", "100%");
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.ColumnSpan = 2;
		tableCell.Controls.Add(new LiteralControl(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListURL_Examples_Text)));
		tableRow.Cells.Add(tableCell);
		workbookUrlControlTable.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableRow.Cells.Add(KPIHelper.CreateIndentCell(1));
		tableCell = new TableCell();
		tableCell.Controls.Add(new LiteralControl(StringResourceManager.GetString(LocStringId.SiteAdminCreateExcelKPI_WorkbookUrlExample1_Text)));
		tableRow.Cells.Add(tableCell);
		workbookUrlControlTable.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.HorizontalAlign = HorizontalAlign.Center;
		tableCell.Controls.Add(new LiteralControl(StringResourceManager.GetString(LocStringId.SiteAdminCreateSharePointKPI_ListURL_Or_Text)));
		tableRow.Cells.Add(tableCell);
		tableCell = new TableCell();
		tableCell.Controls.Add(new LiteralControl(StringResourceManager.GetString(LocStringId.SiteAdminCreateExcelKPI_WorkbookUrlExample2_Text)));
		tableRow.Cells.Add(tableCell);
		workbookUrlControlTable.Rows.Add(tableRow);
		Controls.Add(panel);
		Controls.Add(workbookUrlControlTable);
	}
}
