using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Search.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.WebControls;

internal class CoreResultsToolPart : ToolPart
{
	protected CoreResultsWebPart AssociatedWebPart;

	protected Table ToolPaneTable;

	protected CheckBox ShowRelevanceView;

	protected CheckBox ShowDateView;

	protected DropDownList QueryNumberDropDown;

	public CoreResultsToolPart()
	{
		Title = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SearchActionToolPart_Title);
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		ApplyQueryNumberChanges();
		ApplyActionLinkChanges();
		base.ApplyChanges();
	}

	protected virtual void ApplyActionLinkChanges()
	{
		AssociatedWebPart.RelevanceView = ShowRelevanceView.Checked;
		AssociatedWebPart.DateView = ShowDateView.Checked;
	}

	protected virtual void ApplyQueryNumberChanges()
	{
		AssociatedWebPart.QueryNumber = (QueryId)QueryNumberDropDown.SelectedIndex;
	}

	protected override void CreateChildControls()
	{
		AssociatedWebPart = (CoreResultsWebPart)base.ParentToolPane.SelectedWebPart;
		ToolPaneTable = new Table();
		ToolPaneTable.CellSpacing = 0;
		ToolPaneTable.Attributes.Add("style", "border-width:0px;width:100%;border-collapse:collapse;");
		AddQueryNumberDropDown();
		AddActionLinksCheckBoxes();
		Controls.Add(ToolPaneTable);
		base.CreateChildControls();
	}

	protected virtual void AddQueryNumberDropDown()
	{
		QueryNumberDropDown = new DropDownList();
		string locResourceString = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Query1);
		QueryNumberDropDown.Items.Add(new ListItem(locResourceString, locResourceString));
		string locResourceString2 = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Query2);
		QueryNumberDropDown.Items.Add(new ListItem(locResourceString2, locResourceString2));
		string locResourceString3 = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Query3);
		QueryNumberDropDown.Items.Add(new ListItem(locResourceString3, locResourceString3));
		string locResourceString4 = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Query4);
		QueryNumberDropDown.Items.Add(new ListItem(locResourceString4, locResourceString4));
		string locResourceString5 = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Query5);
		QueryNumberDropDown.Items.Add(new ListItem(locResourceString5, locResourceString5));
		QueryNumberDropDown.ToolTip = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_QueryId_ToolTip);
		AddToolPaneControl(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_QueryId), QueryNumberDropDown, showDottedLine: false);
	}

	protected virtual void AddActionLinksCheckBoxes()
	{
		ShowRelevanceView = CreateToolPaneCheckBox(AssociatedWebPart.RelevanceView, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRRelevanceView), WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRRelevanceViewToolTip));
		AddToolPaneControl(string.Empty, ShowRelevanceView, showDottedLine: false);
		ShowDateView = CreateToolPaneCheckBox(AssociatedWebPart.DateView, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRDateView), WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRDateView_ToolTip));
		AddToolPaneControl(string.Empty, ShowDateView, showDottedLine: false);
	}

	internal CheckBox CreateToolPaneCheckBox(bool ShouldBeChecked, string Label, string ToolTip)
	{
		CheckBox checkBox = new CheckBox();
		checkBox.Text = SPHttpUtility.HtmlEncode(Label);
		checkBox.Checked = ShouldBeChecked;
		checkBox.ToolTip = ToolTip;
		return checkBox;
	}

	internal void AddToolPaneControl(string label, Control newControl, bool showDottedLine)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		if (!string.IsNullOrEmpty(label))
		{
			tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionHead\">"));
			Label label2 = new Label();
			label2.Text = SPHttpUtility.HtmlEncode(label);
			tableCell.Controls.Add(label2);
			tableCell.Controls.Add(new LiteralControl("</div>"));
		}
		tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionBody\"><nobr>"));
		tableCell.Controls.Add(newControl);
		tableCell.Controls.Add(new LiteralControl("</nobr></div>"));
		if (showDottedLine)
		{
			tableCell.Controls.Add(new LiteralControl("<div style='width:100%' class='UserDottedLine'></div>"));
		}
		tableRow.Cells.Add(tableCell);
		ToolPaneTable.Rows.Add(tableRow);
	}
}
