using System;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

public class SearchNavigationToolPart : ScriptToolPart
{
	private SearchNavigationWebPart _NavigationWebPart;

	private HtmlGenericControl controlSection;

	private QueryGroupDropDown _QueryGroupDropDown;

	private TextBox _MaxLinksBeforeOverflow;

	public override string ToolPartQualifier => "NavigationToolPart";

	public SearchNavigationToolPart()
	{
		Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Heading);
	}

	protected override void RenderToolPart(HtmlTextWriter output)
	{
		EnsureChildControls();
		PopulateData();
		base.RenderToolPart(output);
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		base.ApplyChanges();
		if (!string.IsNullOrEmpty(_QueryGroupDropDown.SelectedValue))
		{
			_NavigationWebPart.QueryGroupName = _QueryGroupDropDown.SelectedValue;
		}
		if (int.TryParse(_MaxLinksBeforeOverflow.Text, out var result) && result > 0)
		{
			_NavigationWebPart.MaxLinksBeforeOverflow = result;
			return;
		}
		throw new WebPartPageUserException(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_MaxLinksBeforeOverflow_NonPositiveIntegerError));
	}

	protected override void CreateChildControls()
	{
		_NavigationWebPart = (SearchNavigationWebPart)base.ParentToolPane.SelectedWebPart;
		string searchSettingsLinkHtml = ScriptToolPart.GetSearchSettingsLinkHtml(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Hyperlink_SearchSettings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Tooltip_Hyperlink_SearchSettings));
		string text = string.Format(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Prompt_Prefix_SearchSettings)), searchSettingsLinkHtml);
		Controls.Add(ScriptToolPart.AddToolPaneLabel(text, textAlreadyEncoded: true, appendLineBreak: true));
		if (controlSection == null)
		{
			controlSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_ExpandCategory_Control), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_CollapseCategory_Control), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Category_Control), "searchNavigationSettings", "WSSEndUser_ConfigureSearchNavigationWP", removeUserSectionTitleBorder: true);
			CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(controlSection, "searchNavigationSettings", expandByDefault: true);
			Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
			_QueryGroupDropDown = new QueryGroupDropDown();
			_QueryGroupDropDown.ID = ToolPartQualifier + "_QueryGroupDropDown";
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_QueryGroups), null, _QueryGroupDropDown));
			_MaxLinksBeforeOverflow = new TextBox();
			_MaxLinksBeforeOverflow.ID = ToolPartQualifier + "_MaxLinksBeforeOverflow";
			_MaxLinksBeforeOverflow.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_MaxLinksBeforeOverflow_Tooltip);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_MaxLinksBeforeOverflow_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_MaxLinksBeforeOverflow_Tooltip), _MaxLinksBeforeOverflow));
			controlSection.Controls.Add(subSectionPanel);
		}
		base.CreateChildControls();
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	private void PopulateData()
	{
		if (_NavigationWebPart != null)
		{
			if (_QueryGroupDropDown != null)
			{
				_QueryGroupDropDown.FillPageQueryGroups(_NavigationWebPart.QueryGroupName);
			}
			_MaxLinksBeforeOverflow.Text = _NavigationWebPart.MaxLinksBeforeOverflow.ToString();
		}
	}
}
