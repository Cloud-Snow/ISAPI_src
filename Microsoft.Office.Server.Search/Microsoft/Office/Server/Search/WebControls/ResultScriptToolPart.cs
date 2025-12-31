using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

public class ResultScriptToolPart : ResultsToolPart
{
	private const int _RowsToDisplayInTextArea = 5;

	private DisplayTemplateDropDown _ControlTemplateDropDown;

	private DisplayTemplateDropDown _ItemTemplateDropDown;

	private TextBox _SortOrdersTextBox;

	private TextBox _HitHighlightedPropertiesTextBox;

	private TextBox _AdvancedURLTextBox;

	private CheckBox _RankedResultsCheckBox = new CheckBox();

	private CheckBox _PromotedResultsCheckBox = new CheckBox();

	private CheckBox _DidYouMeanCheckBox = new CheckBox();

	private CheckBox _PersonalFavoritesCheckBox = new CheckBox();

	private CheckBox _SearchCenterLinkCheckBox = new CheckBox();

	private CheckBox _AdvancedLinkCheckBox = new CheckBox();

	private CheckBox _ResultCountCheckBox = new CheckBox();

	private CheckBox _LanguageDropdownCheckBox = new CheckBox();

	private CheckBox _SortDropdownCheckBox = new CheckBox();

	private CheckBox _PagingCheckBox = new CheckBox();

	private CheckBox _PreferencesLinkCheckBox = new CheckBox();

	private CheckBox _AlertMeLinkCheckBox = new CheckBox();

	private CheckBox _ShowViewDuplicatesCheckBox = new CheckBox();

	private RadioButton _ResultTypesRadioButton = new RadioButton();

	private RadioButton _ItemTemplateRadioButton = new RadioButton();

	private string radioButtonGroupName = "ResultTypesRadioButtonGroup";

	private DropDownList _ResultTypesDropDown = new DropDownList();

	private string defaultResultTypeValue = "UseAllResultTypes";

	private ResultItemTypeManager _ResultItemTypeManager;

	private HtmlGenericControl templateSection;

	public override string ToolPartQualifier => "ResultScriptToolPart";

	public ResultScriptToolPart()
	{
		Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Heading);
	}

	public override void RenderControl(HtmlTextWriter writer)
	{
		base.RenderControl(writer);
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		base.ApplyChanges();
		if (_ResultTypesRadioButton.Checked)
		{
			if (!_ResultTypesDropDown.SelectedValue.Equals(defaultResultTypeValue))
			{
				resultScriptWebPart.ResultTypeId = _ResultTypesDropDown.SelectedValue;
			}
			else
			{
				resultScriptWebPart.ResultTypeId = null;
			}
			resultScriptWebPart.SelectedProperties = ResultScriptWebPart.DefaultSelectedProperties;
			resultScriptWebPart.ItemTemplateId = null;
		}
		else
		{
			resultScriptWebPart.ResultTypeId = null;
			resultScriptWebPart.ItemTemplateId = _ItemTemplateDropDown.SelectedValue;
			resultScriptWebPart.HitHighlightedPropertiesJson = _HitHighlightedPropertiesTextBox.Text;
		}
		resultScriptWebPart.BypassResultTypes = !_ResultTypesRadioButton.Checked;
		resultScriptWebPart.RenderTemplateId = _ControlTemplateDropDown.SelectedValue;
		if (int.TryParse(_NumOfItemsTextBox.Text, out var result))
		{
			resultScriptWebPart.ResultsPerPage = result;
		}
		else
		{
			ShowError(_NumOfItemsTextBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ToolPart_Error_ValueNotInteger));
		}
		resultScriptWebPart.ShowResults = _RankedResultsCheckBox.Checked;
		resultScriptWebPart.ShowBestBets = _PromotedResultsCheckBox.Checked;
		resultScriptWebPart.ShowDidYouMean = _DidYouMeanCheckBox.Checked;
		resultScriptWebPart.ShowPersonalFavorites = _PersonalFavoritesCheckBox.Checked;
		resultScriptWebPart.ShowUpScopeMessage = _SearchCenterLinkCheckBox.Checked;
		resultScriptWebPart.ShowAdvancedLink = _AdvancedLinkCheckBox.Checked;
		resultScriptWebPart.ShowViewDuplicates = _ShowViewDuplicatesCheckBox.Checked;
		if (_AdvancedLinkCheckBox.Checked)
		{
			resultScriptWebPart.AdvancedSearchPageAddress = _AdvancedURLTextBox.Text;
		}
		resultScriptWebPart.ShowResultCount = _ResultCountCheckBox.Checked;
		resultScriptWebPart.ShowLanguageOptions = _LanguageDropdownCheckBox.Checked;
		resultScriptWebPart.ShowSortOptions = _SortDropdownCheckBox.Checked;
		if (resultScriptWebPart.ShowSortOptions)
		{
			resultScriptWebPart.AvailableSortsJson = _SortOrdersTextBox.Text;
		}
		resultScriptWebPart.ShowPaging = _PagingCheckBox.Checked;
		resultScriptWebPart.ShowPreferencesLink = _PreferencesLinkCheckBox.Checked;
		resultScriptWebPart.ShowAlertMe = _AlertMeLinkCheckBox.Checked;
	}

	protected override void CreateChildControls()
	{
		resultScriptWebPart = (ResultScriptWebPart)base.ParentToolPane.SelectedWebPart;
		base.CreateChildControls();
		PopulateData();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		CreateClientScripts();
		base.OnPreRender(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	private void CreateClientScripts()
	{
		AddSetDisabledPropertyClientScript();
	}

	private void AddSetDisabledPropertyClientScript()
	{
		string setDisabledPropertyScript = ScriptToolPart.GetSetDisabledPropertyScript();
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(ResultScriptToolPart), "setDisabledProperty", setDisabledPropertyScript);
	}

	protected override void CreateSections()
	{
		CreateQuerySectionControls();
		CreateTemplateSectionControls();
		CreateSettingsSectionControls();
	}

	protected override void CreateSettingsSectionControls()
	{
		if (settingsSection == null)
		{
			settingsSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ExpandCategory_Settings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_CollapseCategory_Settings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Category_Settings), "searchResultsSettings", "WSSEndUser_ConfigureSearchResultsWP", removeUserSectionTitleBorder: true);
			Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneSubHeading(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Heading_ResultsSettings)));
			_NumOfItemsTextBox = new TextBox();
			_NumOfItemsTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_NumberOfResults);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_NumberOfResults), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_NumberOfResults), _NumOfItemsTextBox));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_RankedResultsCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_RankedResults), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_RankedResults)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_PromotedResultsCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_PromotedResults), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_PromotedResults)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_DidYouMeanCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_DidYouMean), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_DidYouMean)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_PersonalFavoritesCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_PersonalFavorites), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_PersonalFavorites)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_ShowViewDuplicatesCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ViewDuplicates), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ViewDuplicates)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_SearchCenterLinkCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_SearchNavigationMenu), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_SearchNavigationMenu)));
			string format = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_SpecifySearchCenter));
			string searchSettingsLinkHtml = ScriptToolPart.GetSearchSettingsLinkHtml(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Hyperlink_SearchSettings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.NavigationToolPart_Tooltip_Hyperlink_SearchSettings));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneLabel(string.Format(format, searchSettingsLinkHtml), textAlreadyEncoded: true, appendLineBreak: true));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneSubHeading(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Heading_ResultsControlSettings)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_AdvancedLinkCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_AdvancedLink), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_AdvancedLink)));
			_AdvancedURLTextBox = new TextBox();
			_AdvancedURLTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_AdvancedURL);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_AdvancedURL), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_AdvancedURL), _AdvancedURLTextBox));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_ResultCountCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ResultCount), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ResultCount)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_LanguageDropdownCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Language), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_Language)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_SortDropdownCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Sort), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_Sort)));
			subSectionPanel.Controls.Add(new LiteralControl("<br />"));
			_SortOrdersTextBox = new TextBox();
			_SortOrdersTextBox.TextMode = TextBoxMode.MultiLine;
			_SortOrdersTextBox.Rows = 5;
			_SortOrdersTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_SortOrders);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_SortOrders), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_SortOrders), _SortOrdersTextBox));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_PagingCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Paging), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_Paging)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_PreferencesLinkCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Preferences), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_Preferences)));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_AlertMeLinkCheckBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_AlertMe), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_AlertMe)));
			subSectionPanel.Controls.Add(new LiteralControl("<br />"));
			settingsSection.Controls.Add(subSectionPanel);
		}
	}

	private void CreateTemplateSectionControls()
	{
		if (templateSection == null)
		{
			templateSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ExpandCategory_Template), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_CollapseCategory_Template), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Category_Template), "searchResultsTemplate", "WSSEndUser_ConfigureSearchResultsWP", removeUserSectionTitleBorder: true);
			Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
			string text = null;
			_ControlTemplateDropDown = new DisplayTemplateDropDown("SearchResults", "Control");
			_ControlTemplateDropDown.ID = ToolPartQualifier + "ControlTemplateDropDown";
			_ControlTemplateDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ControlTemplate);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Heading_ControlTemplate), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ControlTemplate), _ControlTemplateDropDown));
			string text2 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Hyperlink_ControlTemplates));
			if (SPContext.Current != null && SPContext.Current.Site != null)
			{
				string urlToEncode = ((!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU()) ? (SPUtility.GetWebLayoutsFolder(SPContext.Current.Site.RootWeb) + Microsoft.Office.Server.Search.Administration.SearchAdminUtils.Pages.DisplayTemplatesView) : (SPContext.Current.Site.GetCatalog(SPListTemplateType.MasterPageCatalog).RootFolder.ServerRelativeUrl + Microsoft.Office.Server.Search.Administration.SearchAdminUtils.Pages.DisplayTemplatesCatalog));
				string text3 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_CustomizeControlTemplate));
				string text4 = "<a href='" + HttpEncodingUtility.UrlPathEncode(urlToEncode) + "' title='" + text3 + "' target='_blank'>" + text2 + "</a>";
				text2 = text4;
			}
			text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_CustomizeControlTemplates));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneLabel(string.Format(text, text2), textAlreadyEncoded: true, appendLineBreak: true));
			_ResultTypesRadioButton = new RadioButton();
			_ResultTypesRadioButton.GroupName = radioButtonGroupName;
			_ResultTypesRadioButton.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_UseResultTypes));
			_ResultTypesRadioButton.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_UseResultTypes);
			_ResultTypesDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_UseResultTypes);
			Panel subSectionPanel2 = ScriptToolPart.GetSubSectionPanel();
			_ResultTypesDropDown = new DropDownList();
			_ResultTypesDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ResultTypesDropDown);
			subSectionPanel2.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ResultTypesDropDown), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ResultTypesDropDown), _ResultTypesDropDown));
			string text5 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Hyperlink_ResultTypes));
			if (SPContext.Current != null)
			{
				string webLayoutsFolder = SPUtility.GetWebLayoutsFolder(SPContext.Current.Web);
				string text6 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ConfigureResultTypes));
				string urlToEncode2 = webLayoutsFolder + ManageResultTypes.pageUrl + "?level=" + SearchObjectAdminPageBase.LevelParameterValues[SearchObjectLevel.SPWeb];
				text5 = "<a href='" + HttpEncodingUtility.UrlPathEncode(urlToEncode2) + "' title='" + text6 + "' target='_blank'>" + text5 + "</a>";
			}
			text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ConfigureResultTypes));
			subSectionPanel2.Controls.Add(ScriptToolPart.AddToolPaneLabel(string.Format(text, text5), textAlreadyEncoded: true, appendLineBreak: true));
			subSectionPanel.Controls.Add(_ResultTypesRadioButton);
			subSectionPanel.Controls.Add(subSectionPanel2);
			_ItemTemplateRadioButton = new RadioButton();
			_ItemTemplateRadioButton.GroupName = radioButtonGroupName;
			_ItemTemplateRadioButton.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_UseItemTemplate));
			_ItemTemplateRadioButton.ToolTip = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_UseItemTemplate));
			Panel subSectionPanel3 = ScriptToolPart.GetSubSectionPanel();
			_ItemTemplateDropDown = new DisplayTemplateDropDown("SearchResults", "Item");
			_ItemTemplateDropDown.ID = ToolPartQualifier + "ItemTemplateDropDown";
			_ItemTemplateDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ItemTemplate);
			string text7 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Hyperlink_ItemTemplates));
			if (SPContext.Current != null && SPContext.Current.Site != null)
			{
				string urlToEncode3 = ((!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU()) ? (SPUtility.GetWebLayoutsFolder(SPContext.Current.Site.RootWeb) + Microsoft.Office.Server.Search.Administration.SearchAdminUtils.Pages.DisplayTemplatesView) : (SPContext.Current.Site.GetCatalog(SPListTemplateType.MasterPageCatalog).RootFolder.ServerRelativeUrl + Microsoft.Office.Server.Search.Administration.SearchAdminUtils.Pages.DisplayTemplatesCatalog));
				string text8 = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_CustomizeControlTemplate));
				string text9 = "<a href='" + HttpEncodingUtility.UrlPathEncode(urlToEncode3) + "' title='" + text8 + "' target='_blank'>" + text7 + "</a>";
				text7 = text9;
			}
			text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ConfigureResultTypes));
			subSectionPanel3.Controls.Add(new LiteralControl("<br />"));
			subSectionPanel3.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Heading_ItemTemplate), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_ItemTemplate), _ItemTemplateDropDown));
			subSectionPanel3.Controls.Add(ScriptToolPart.AddToolPaneLabel(string.Format(text, text7), textAlreadyEncoded: true, appendLineBreak: true));
			_HitHighlightedPropertiesTextBox = new TextBox();
			_HitHighlightedPropertiesTextBox.TextMode = TextBoxMode.MultiLine;
			_HitHighlightedPropertiesTextBox.Rows = 5;
			_HitHighlightedPropertiesTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_HitHighlightedProperties);
			subSectionPanel3.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_HitHighlightedProperties), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Tooltip_HitHighlightedProperties), _HitHighlightedPropertiesTextBox));
			subSectionPanel.Controls.Add(_ItemTemplateRadioButton);
			subSectionPanel.Controls.Add(subSectionPanel3);
			templateSection.Controls.Add(subSectionPanel);
		}
	}

	protected override void CreateQuerySectionControls()
	{
		if (querySection != null)
		{
			return;
		}
		querySection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ExpandCategory_Criteria), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_CollapseCategory_Criteria), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_Category_Criteria), "searchResultsCriteria", "WSSEndUser_ConfigureSearchResultsWP", removeUserSectionTitleBorder: true);
		CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(querySection, "searchResultsCriteria", expandByDefault: true);
		Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
		_QueryGroupDropDown = new QueryGroupDropDown();
		_QueryGroupDropDown.ID = ToolPartQualifier + "QueryGroupDropDown";
		_QueryBuilderMessage = new Label();
		subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryGroup), null, _QueryGroupDropDown));
		_LaunchQueryBuilder = new Button();
		_LaunchQueryBuilder.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ToolPart_QueryBuilder);
		_LaunchQueryBuilder.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ToolPart_Tooltip_QueryBuilder);
		string text = string.Empty;
		if (HttpContext.Current != null)
		{
			text = HttpContext.Current.Request.RawUrl;
		}
		_LaunchQueryBuilder.OnClientClick = "Search.Configuration.QueryBuilder.launchQueryBuilder('" + text + "','" + SPContext.Current.ListId.ToString("B") + "','" + SPContext.Current.ItemId + "'," + resultScriptWebPart.ResultsPerPage + "'," + resultScriptWebPart.UseSimplifiedQueryBuilder + ",'" + SPHttpUtility.EcmaScriptStringLiteralEncode(base.FormFieldNameForQuery) + "');return false;";
		if (resultScriptWebPart.UseSharedDataProvider)
		{
			_LaunchQueryBuilder.Enabled = false;
		}
		subSectionPanel.Controls.Add(_LaunchQueryBuilder);
		subSectionPanel.Controls.Add(new LiteralControl("<br />"));
		subSectionPanel.Controls.Add(new LiteralControl("<br />"));
		Label label = new Label();
		label.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_QueryBuilderHelpText);
		subSectionPanel.Controls.Add(label);
		subSectionPanel.Controls.Add(new LiteralControl("<br />"));
		string hiddenFieldInitialValue = string.Empty;
		if (Page != null && Page.Request != null && Page.Request.Form != null && !string.IsNullOrEmpty(Page.Request.Form[base.FormFieldNameForQuery]))
		{
			hiddenFieldInitialValue = Page.Request.Form[base.FormFieldNameForQuery];
		}
		else if (!resultScriptWebPart.UseSharedDataProvider && resultScriptWebPart.DataProvider != null)
		{
			Microsoft.Office.Server.Search.WebControls.QueryBuilderState queryBuilderState = new Microsoft.Office.Server.Search.WebControls.QueryBuilderState();
			queryBuilderState.QueryTemplate = resultScriptWebPart.DataProvider.QueryTemplate;
			queryBuilderState.Async = resultScriptWebPart.DataProvider.AsynchronousResultRetrieval;
			queryBuilderState.RankModelId = resultScriptWebPart.DataProvider.FallbackRankingModelID;
			queryBuilderState.Sorts = resultScriptWebPart.DataProvider.FallbackSort;
			queryBuilderState.SourceId = resultScriptWebPart.DataProvider.SourceID;
			queryBuilderState.SourceName = resultScriptWebPart.DataProvider.SourceName;
			queryBuilderState.SourceLevel = resultScriptWebPart.DataProvider.SourceLevel;
			queryBuilderState.CollapseSpecification = resultScriptWebPart.DataProvider.CollapseSpecification;
			queryBuilderState.Properties = resultScriptWebPart.DataProvider.Properties;
			queryBuilderState.ClientType = resultScriptWebPart.DataProvider.ClientType;
			queryBuilderState.EnableQueryRules = resultScriptWebPart.DataProvider.EnableQueryRules;
			queryBuilderState.TrimDuplicates = resultScriptWebPart.DataProvider.TrimDuplicates;
			queryBuilderState.TimeZoneId = resultScriptWebPart.DataProvider.TimeZoneId;
			if (resultScriptWebPart.DataProvider.FallbackRefinementFilters != null)
			{
				queryBuilderState.Filters = resultScriptWebPart.DataProvider.FallbackRefinementFilters.ToArray();
			}
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			hiddenFieldInitialValue = javaScriptSerializer.Serialize(queryBuilderState);
		}
		SPPageContentManager.RegisterHiddenField(Page, base.FormFieldNameForQuery, hiddenFieldInitialValue);
		subSectionPanel.Controls.Add(new LiteralControl("<br />"));
		querySection.Controls.Add(subSectionPanel);
	}

	private void PopulateResultTypesDropDown(string resultTypeId)
	{
		_ResultTypesDropDown.Items.Add(new ListItem(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ResultScriptToolPart_ResultTypesDropDown_Default)), defaultResultTypeValue));
		if (!(SPServiceContext.Current != null) || SPContext.Current == null)
		{
			return;
		}
		try
		{
			_ResultItemTypeManager = new ResultItemTypeManager(SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1712341u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Getting SearchServiceApplication proxy failed: {0}", ex);
		}
		if (_ResultItemTypeManager == null)
		{
			return;
		}
		ICollection<ResultItemType> resultItemTypes = _ResultItemTypeManager.GetResultItemTypes(new SearchObjectOwner(SearchObjectLevel.SPWeb, SPContext.Current.Web), includeHigherLevel: true);
		foreach (ResultItemType item in resultItemTypes)
		{
			_ResultTypesDropDown.Items.Add(new ListItem(item.Name, item.ID.ToString()));
		}
		if (!string.IsNullOrEmpty(resultTypeId))
		{
			ListItem listItem = _ResultTypesDropDown.Items.FindByValue(resultTypeId);
			if (listItem != null)
			{
				_ResultTypesDropDown.SelectedValue = resultTypeId;
			}
		}
		else
		{
			_ResultTypesDropDown.SelectedValue = defaultResultTypeValue;
		}
	}

	private void PopulateData()
	{
		_NumOfItemsTextBox.Text = resultScriptWebPart.ResultsPerPage.ToString();
		_RankedResultsCheckBox.Checked = resultScriptWebPart.ShowResults;
		_PromotedResultsCheckBox.Checked = resultScriptWebPart.ShowBestBets;
		_DidYouMeanCheckBox.Checked = resultScriptWebPart.ShowDidYouMean;
		_PersonalFavoritesCheckBox.Checked = resultScriptWebPart.ShowPersonalFavorites;
		_SearchCenterLinkCheckBox.Checked = resultScriptWebPart.ShowUpScopeMessage;
		_AdvancedLinkCheckBox.Checked = resultScriptWebPart.ShowAdvancedLink;
		_ShowViewDuplicatesCheckBox.Checked = resultScriptWebPart.ShowViewDuplicates;
		if (!string.IsNullOrEmpty(resultScriptWebPart.AdvancedSearchPageAddress))
		{
			_AdvancedURLTextBox.Text = resultScriptWebPart.AdvancedSearchPageAddress;
		}
		_AdvancedURLTextBox.Enabled = _AdvancedLinkCheckBox.Checked;
		_ResultCountCheckBox.Checked = resultScriptWebPart.ShowResultCount;
		_LanguageDropdownCheckBox.Checked = resultScriptWebPart.ShowLanguageOptions;
		_SortDropdownCheckBox.Checked = resultScriptWebPart.ShowSortOptions;
		if (resultScriptWebPart.AvailableSorts != null)
		{
			_SortOrdersTextBox.Text = resultScriptWebPart.AvailableSortsJson;
		}
		_SortOrdersTextBox.Enabled = resultScriptWebPart.ShowSortOptions;
		_PagingCheckBox.Checked = resultScriptWebPart.ShowPaging;
		_PreferencesLinkCheckBox.Checked = resultScriptWebPart.ShowPreferencesLink;
		_AlertMeLinkCheckBox.Checked = resultScriptWebPart.ShowAlertMe;
		_ControlTemplateDropDown.FillTemplateDropDown(resultScriptWebPart.RenderTemplateId);
		_ItemTemplateDropDown.FillTemplateDropDown(resultScriptWebPart.ItemTemplateId);
		if (resultScriptWebPart.HitHighlightedProperties != null)
		{
			_HitHighlightedPropertiesTextBox.Text = resultScriptWebPart.HitHighlightedPropertiesJson;
		}
		PopulateResultTypesDropDown(resultScriptWebPart.ResultTypeId);
		_ItemTemplateRadioButton.Checked = resultScriptWebPart.BypassResultTypes;
		_ResultTypesRadioButton.Checked = !resultScriptWebPart.BypassResultTypes;
		_ItemTemplateDropDown.Enabled = resultScriptWebPart.BypassResultTypes;
		_HitHighlightedPropertiesTextBox.Enabled = resultScriptWebPart.BypassResultTypes;
		_ResultTypesDropDown.Enabled = !resultScriptWebPart.BypassResultTypes;
		_SortDropdownCheckBox.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_SortOrdersTextBox.ClientID) + "', !this.checked);";
		_AdvancedLinkCheckBox.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_AdvancedURLTextBox.ClientID) + "', !this.checked);";
		_ResultTypesRadioButton.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_ItemTemplateDropDown.ClientID) + ";" + SPHttpUtility.EcmaScriptStringLiteralEncode(_HitHighlightedPropertiesTextBox.ClientID) + "', this.checked);SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_ResultTypesDropDown.ClientID) + "', !this.checked);";
		_ItemTemplateRadioButton.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_ItemTemplateDropDown.ClientID) + ";" + SPHttpUtility.EcmaScriptStringLiteralEncode(_HitHighlightedPropertiesTextBox.ClientID) + "', !this.checked);SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_ResultTypesDropDown.ClientID) + "', this.checked);";
	}
}
