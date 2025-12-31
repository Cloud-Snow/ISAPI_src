using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

internal class CoreResultsToolPart : SearchResultsBaseToolPart
{
	private const int _RowsToDisplayInLocationDescription = 5;

	protected CoreResultsWebPart _SelectedWebpart;

	protected Table _ToolPaneTable;

	protected bool _IsActionLinks;

	protected HtmlGenericControl _LocationSection;

	private string _LocationSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResultsToolPart_LocationSection_Label);

	protected string _LocationSectionId;

	protected DropDownList _LocationDropDownList;

	private string _LocationDropDownListLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResultsToolPart_Location_Label);

	private string _LocationDropDownListToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResultsToolPart_Location_Tooltip);

	protected Label _LocationTypeLabelControl;

	protected TextBox _LocationDescriptionTextBox;

	private string _LocationTypeLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LocationType_Label);

	private string _LocationDescriptionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LocationDescription_Label);

	protected List<bool> _IsSharepointLocationList = new List<bool>();

	protected List<string> _LocationDescriptions = new List<string>();

	protected bool _SelectedLocationSharepoint;

	private string _LocationTypeLocalSharepoint = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_FederatedLocationType_LocalSharepoint_Text);

	private string _LocationTypeOpenSearch = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_FederatedLocationType_OpenSearch_Text);

	protected TextBox _ScopeTextBox;

	private string _ScopeTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRScope);

	private string _ScopeTextBoxToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRScope_ToolTip);

	protected DropDownList _DefaultSortDropDownList;

	private string _DefaultSortDropDownListLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_DefaultSort_Label);

	private string _DefaultSortDropDownListToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_DefaultSort_ToolTip);

	private string _InvalidDefaultSortExceptionMsgError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InvalidPropertyExceptionMsg_Error);

	protected Microsoft.Office.Server.Search.WebControls.SortSelection _SortSelection;

	protected ResultSorting mergedResultSorting;

	protected DropDownList _EnableSpellcheckingDropDownList;

	protected string _EnableSpellcheckingCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSSpellchecking);

	protected string _EnableSpellcheckingCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSSpellchecking_ToolTip);

	private string _InvalidDefaultSpellcheckExceptionMsgError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId._InvalidDefaultSpellcheckExceptionMsgError);

	internal CheckBox _EnableSimilarTypeFindCheckBox;

	protected string _EnableSimilarTypeFindCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableFindSimilarTypeFind);

	protected string _EnableSimilarTypeFindCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableFindSimilarTypeFind_ToolTip);

	internal CheckBox _EnableDocumentPreviewPowerPoint;

	internal CheckBox _EnableDocumentPreviewWord;

	protected string _EnableDocumentPreviewLabelPowerPoint = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowEnablePowerPoint);

	protected string _EnableDocumentPreviewLabelWord = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowEnableWord);

	protected string _EnableDocumentPreviewTooltipPowerPoint = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowTooltipPowerPoint);

	protected string _EnableDocumentPreviewTooltipWord = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowTooltipWord);

	protected string _TotalNumberDocumentPreview = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_TotalPreviewRequest);

	protected string _ConcurrentNumberDocumentPreview = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_ConcurrentPreviewRequest);

	internal TextBox _TotalNumberDocumentPreviewField;

	internal TextBox _ConcurrentNumberDocumentPreviewField;

	protected string _ResubmitSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSResubmitSection);

	internal CheckBox _ResubmitFlagSpellcheckCheckBox;

	protected string _ResubmitFlagSpellcheckCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableSpellcheckOnResubmit);

	protected string _ResubmitFlagSpellcheckCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableSpellcheckOnResubmit_ToolTip);

	internal CheckBox _ResubmitFlagSpellcheckSuggestCheckBox;

	protected string _ResubmitFlagSpellcheckSuggestCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableSpellcheckSuggestOnResubmit);

	protected string _ResubmitFlagSpellcheckSuggestCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableSpellcheckSuggestOnResubmit_ToolTip);

	internal CheckBox _ResubmitFlagStemmingCheckBox;

	protected string _ResubmitFlagStemmingCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableStemmingOnResubmit);

	protected string _ResubmitFlagStemmingCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSEnableStemmingOnResubmit_ToolTip);

	internal Microsoft.Office.Server.Search.WebControls.PreviewHeight _PreviewWindowSize;

	protected string _PreviewWindowSizeLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowSizeLabel);

	protected string _PreviewWindowSizeTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_PreviewWindowSizeTooltip);

	protected string _InvalidPreviewWindowSizeExceptionMsg = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_InvalidPreviewWindowSizeExceptionMsg);

	protected string _InvalidSortXMLFormatMsg = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_InvalidSortXMLFormatMsg);

	protected DropDownList _QuerySideLanguageDropDownList;

	protected string _QuerySideLanguageLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSQuerySideLanguage);

	protected string _QuerySideLanguageTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FSQuerySideLanguage_ToolTip);

	protected TextBox _MoreResultsLinkUrlTextBox;

	private string _MoreResultsLinkUrlTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRMoreLink);

	private string _MoreResultsLinkUrlTextBoxToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRMOreLink_ToolTip);

	protected CheckBox _ShowRelevanceView;

	protected CheckBox _ShowDateView;

	protected CheckBox _ShowWindowsSearch;

	protected CheckBox _ShowAlertMe;

	protected CheckBox _ShowRssLink;

	protected CheckBox _ShowLangPicker;

	private string _QueryNumberDropDownLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QueryId);

	protected DropDownList _QueryNumberDropDown;

	private string _NoneLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoneDropDownListOption_Label);

	protected List<WebControl> actionsLinksOnlyControls = new List<WebControl>();

	protected override string ToolPartTitle => Title;

	protected override string ToolPartQualifier => "CoreResults";

	public CoreResultsToolPart()
		: this(actionLinks: false)
	{
	}

	public CoreResultsToolPart(bool actionLinks)
	{
		_IsActionLinks = actionLinks;
		base.HasQueryOptions = true;
		if (_IsActionLinks)
		{
			Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SearchActionToolPart_Title);
		}
		else
		{
			Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CoreResultsToolPart_Title);
		}
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		if (_IsActionLinks)
		{
			ApplyActionLinkChanges();
		}
		ApplyLocationSectionChanges();
		ApplyQueryNumberChanges();
		base.ApplyChanges();
	}

	protected virtual void ApplyActionLinkChanges()
	{
		_SelectedWebpart.RelevanceView = !base.ISFast && _ShowRelevanceView.Checked;
		_SelectedWebpart.DateView = !base.ISFast && _ShowDateView.Checked;
		_SelectedWebpart.ShowWindowsSearch = _ShowWindowsSearch.Checked;
		if (!base.ISFast)
		{
			_SelectedWebpart.DisplayAlertMeLink = _ShowAlertMe.Checked;
		}
		_SelectedWebpart.DisplayRSSLink = _ShowRssLink.Checked;
		_SelectedWebpart.ShowLangPicker = _ShowLangPicker.Checked;
	}

	protected virtual void ApplyQueryNumberChanges()
	{
		_SelectedWebpart.QueryNumber = (QueryId)_QueryNumberDropDown.SelectedIndex;
	}

	protected override void CreateChildControls()
	{
		_SelectedWebpart = (CoreResultsWebPart)base.ParentToolPane.SelectedWebPart;
		IdentifyAndSetLocationType();
		_ToolPaneTable = new Table();
		_ToolPaneTable.CellSpacing = 0;
		_ToolPaneTable.Attributes.Add("style", "border-width:0px;width:100%;border-collapse:collapse;");
		AddQueryNumberDropDown();
		AddActionLinksCheckBoxes();
		CreateLocationSection();
		PopulateLocationSection();
		Controls.Add(_ToolPaneTable);
		if (!_IsActionLinks)
		{
			foreach (WebControl actionsLinksOnlyControl in actionsLinksOnlyControls)
			{
				actionsLinksOnlyControl.Style.Add(HtmlTextWriterStyle.Display, "none");
				actionsLinksOnlyControl.Visible = false;
			}
		}
		base.CreateChildControls();
	}

	protected virtual void AddQueryNumberDropDown()
	{
		_QueryNumberDropDown = new DropDownList();
		string locResourceString = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Query1);
		_QueryNumberDropDown.Items.Add(new ListItem(locResourceString, locResourceString));
		string locResourceString2 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Query2);
		_QueryNumberDropDown.Items.Add(new ListItem(locResourceString2, locResourceString2));
		string locResourceString3 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Query3);
		_QueryNumberDropDown.Items.Add(new ListItem(locResourceString3, locResourceString3));
		string locResourceString4 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Query4);
		_QueryNumberDropDown.Items.Add(new ListItem(locResourceString4, locResourceString4));
		string locResourceString5 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Query5);
		_QueryNumberDropDown.Items.Add(new ListItem(locResourceString5, locResourceString5));
		_QueryNumberDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QueryId_ToolTip);
		if (_SelectedWebpart != null)
		{
			_QueryNumberDropDown.SelectedIndex = (int)_SelectedWebpart.QueryNumber;
		}
	}

	protected virtual void AddActionLinksCheckBoxes()
	{
		if (!base.ISFast)
		{
			_ShowRelevanceView = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.RelevanceView, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRelevanceView), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRelevanceViewToolTip));
			actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowRelevanceView, showDottedLine: false));
			_ShowDateView = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.DateView, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDateView), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDateView_ToolTip));
			actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowDateView, showDottedLine: false));
		}
		_ShowWindowsSearch = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.ShowWindowsSearch, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplaySearchProvider), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplaySearchProvider_ToolTip));
		actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowWindowsSearch, showDottedLine: false));
		if (!base.ISFast)
		{
			_ShowAlertMe = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.DisplayAlertMeLink, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplayAlertMe), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplayAlertMe_ToolTip));
			actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowAlertMe, showDottedLine: false));
		}
		_ShowRssLink = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.DisplayRSSLink, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplayRSSLink), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDisplayRSSLink_ToolTip));
		actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowRssLink, showDottedLine: false));
		_ShowLangPicker = SearchResultsBaseToolPart.CreateToolPaneCheckBox(_SelectedWebpart.ShowLangPicker, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ShowLangPicker), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ShowLangPicker_ToolTip));
		actionsLinksOnlyControls.Add(AddToolPaneControl(string.Empty, _ShowLangPicker, showDottedLine: false));
	}

	protected virtual void CreateLocationSection()
	{
		Table table = SearchResultsBaseToolPart.CreateSectionTable();
		_LocationSectionId = ToolPartQualifier + "_LocationSection";
		_LocationSection = SearchResultsBaseToolPart.CreateToolPartToggleSwitch(this, string.Format(_ExpandToggleSwitchTooltip, _LocationSectionLabel), string.Format(_CollapseToggleSwitchTooltip, _LocationSectionLabel), _LocationSectionLabel, _LocationSectionId, null);
		_LocationSection.Controls.Add(table);
		_LocationDropDownList = new DropDownList();
		_LocationDropDownList.ToolTip = _LocationDropDownListToolTip;
		_LocationDropDownList.AutoPostBack = false;
		AddToolPaneControl(table, _LocationDropDownListLabel, _LocationDropDownList, ShowDottedLine: false);
		_LocationTypeLabelControl = new Label();
		AddToolPaneControl(table, _LocationTypeLabel, _LocationTypeLabelControl, ShowDottedLine: false);
		_LocationDescriptionTextBox = new TextBox();
		_LocationDescriptionTextBox.Enabled = false;
		_LocationDescriptionTextBox.TextMode = TextBoxMode.MultiLine;
		_LocationDescriptionTextBox.Rows = 5;
		AddToolPaneControl(table, _LocationDescriptionLabel, _LocationDescriptionTextBox, ShowDottedLine: false);
		_ScopeTextBox = new TextBox();
		_ScopeTextBox.ToolTip = _ScopeTextBoxToolTip;
		_ScopeTextBox.AutoPostBack = false;
		AddToolPaneControl(table, _ScopeTextBoxLabel, _ScopeTextBox, ShowDottedLine: false);
	}

	protected virtual void PopulateLocationSection()
	{
		if (_LocationDropDownList == null)
		{
			ULS.SendTraceTag(1684942953u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_LocationDropDownList is null. Not populating the location section.");
			return;
		}
		_LocationDropDownList.Items.Add(new ListItem(_NoneLabel, "None"));
		_IsSharepointLocationList.Add(item: false);
		_LocationDescriptions.Add(_NoneLabel);
		if (SPServiceContext.Current == null)
		{
			return;
		}
		LocationConfigurationCollection locationConfigurations = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations;
		if (locationConfigurations == null)
		{
			return;
		}
		int num = 1;
		int num2 = 0;
		_SelectedLocationSharepoint = _IsSharepointLocationList[num2];
		foreach (LocationConfiguration item2 in locationConfigurations)
		{
			ListItem item = new ListItem(item2.Name, item2.InternalName);
			_LocationDropDownList.Items.Add(item);
			_IsSharepointLocationList.Add(item2.Type == LocationType.LocalSharepoint);
			if (!string.IsNullOrEmpty(item2.AdminDescription))
			{
				_LocationDescriptions.Add(item2.AdminDescription);
			}
			else
			{
				_LocationDescriptions.Add(string.Empty);
			}
			if (!string.IsNullOrEmpty(_SelectedWebpart.Location) && item2.InternalName.Equals(_SelectedWebpart.Location, StringComparison.InvariantCulture))
			{
				num2 = num;
			}
			num++;
		}
		int num3 = UniqueID.IndexOf("$Edit", StringComparison.OrdinalIgnoreCase);
		if (num3 > 0)
		{
			string text = UniqueID.Substring(0, num3);
			if (!string.IsNullOrEmpty(text))
			{
				text = text.Replace("$", "_");
				string value = "document.forms[MSOWebPartPageFormName]." + text + "_MSOTlPn_AppBtn.disabled = true;";
				_LocationDropDownList.Attributes.Add("onchange", value);
			}
		}
		_LocationDropDownList.SelectedIndex = num2;
		_ScopeTextBox.Text = (string.IsNullOrEmpty(_SelectedWebpart.Scope) ? string.Empty : _SelectedWebpart.Scope);
		_SelectedLocationSharepoint = _IsSharepointLocationList[num2];
		string text2 = (_SelectedLocationSharepoint ? _LocationTypeLocalSharepoint : _LocationTypeOpenSearch);
		if (num2 != 0)
		{
			_LocationTypeLabelControl.Text = text2;
		}
		_LocationDescriptionTextBox.Text = _LocationDescriptions[num2];
	}

	protected virtual void ApplyLocationSectionChanges()
	{
		if (_LocationDropDownList != null)
		{
			_SelectedWebpart.Location = string.Empty;
			int selectedIndex = _LocationDropDownList.SelectedIndex;
			if (selectedIndex > 0)
			{
				_SelectedWebpart.Location = _LocationDropDownList.SelectedItem.Value;
			}
		}
		if (_ScopeTextBox != null)
		{
			_SelectedWebpart.Scope = (string.IsNullOrEmpty(_ScopeTextBox.Text) ? string.Empty : _ScopeTextBox.Text);
		}
	}

	protected override void AddResultsQueryOptionsSectionControls(Table SectionTable)
	{
		if (SectionTable == null)
		{
			throw new ArgumentNullException("SectionTable");
		}
		if (base.ISFast && !_IsActionLinks)
		{
			_EnableSpellcheckingDropDownList = new DropDownList();
			_EnableSpellcheckingDropDownList.ToolTip = _EnableSpellcheckingCheckBoxTooltip;
			AddToolPaneControl(SectionTable, _EnableSpellcheckingCheckBoxLabel, _EnableSpellcheckingDropDownList, ShowDottedLine: true);
			Table table = SearchResultsBaseToolPart.CreateSectionTable();
			AddToolPaneControl(SectionTable, _ResubmitSectionLabel, table, ShowDottedLine: true);
			_ResubmitFlagSpellcheckCheckBox = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: false, _ResubmitFlagSpellcheckCheckBoxLabel, _ResubmitFlagSpellcheckCheckBoxTooltip);
			AddToolPaneControl(table, null, _ResubmitFlagSpellcheckCheckBox, ShowDottedLine: false);
			_ResubmitFlagStemmingCheckBox = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: false, _ResubmitFlagStemmingCheckBoxLabel, _ResubmitFlagStemmingCheckBoxTooltip);
			AddToolPaneControl(table, null, _ResubmitFlagStemmingCheckBox, ShowDottedLine: false);
			_ResubmitFlagSpellcheckSuggestCheckBox = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: false, _ResubmitFlagSpellcheckSuggestCheckBoxLabel, _ResubmitFlagSpellcheckSuggestCheckBoxTooltip);
			AddToolPaneControl(table, null, _ResubmitFlagSpellcheckSuggestCheckBox, ShowDottedLine: false);
		}
		if (!_IsActionLinks)
		{
			_QuerySideLanguageDropDownList = new DropDownList();
			_QuerySideLanguageDropDownList.ToolTip = _QuerySideLanguageTooltip;
			AddToolPaneControl(SectionTable, _QuerySideLanguageLabel, _QuerySideLanguageDropDownList, ShowDottedLine: false);
		}
		AddToolPaneControl(SectionTable, _QueryNumberDropDownLabel, _QueryNumberDropDown, ShowDottedLine: false);
		base.AddResultsQueryOptionsSectionControls(SectionTable);
	}

	protected override void PopulateResultsQueryOptionsSection()
	{
		if (base.ISFast && !_IsActionLinks)
		{
			ResubmitFlag resubmitFlag = _SelectedWebpart.ResubmitFlag;
			_ResubmitFlagSpellcheckCheckBox.Checked = (resubmitFlag & ResubmitFlag.EnableSpellcheckOnResubmit) == ResubmitFlag.EnableSpellcheckOnResubmit;
			_ResubmitFlagSpellcheckSuggestCheckBox.Checked = (resubmitFlag & ResubmitFlag.EnableSpellcheckSuggestOnResubmit) == ResubmitFlag.EnableSpellcheckSuggestOnResubmit;
			_ResubmitFlagStemmingCheckBox.Checked = (resubmitFlag & ResubmitFlag.EnableStemmingOnResubmit) == ResubmitFlag.EnableStemmingOnResubmit;
			if (_EnableSpellcheckingDropDownList != null)
			{
				int selectedIndex = 0;
				int num = 0;
				foreach (SpellcheckMode value in Enum.GetValues(typeof(SpellcheckMode)))
				{
					_EnableSpellcheckingDropDownList.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId("SpellcheckMode_" + value), value.ToString()));
					if (value.ToString().Equals(_SelectedWebpart.SpellcheckingMode.ToString(), StringComparison.InvariantCulture))
					{
						selectedIndex = num;
					}
					num++;
				}
				_EnableSpellcheckingDropDownList.SelectedIndex = selectedIndex;
			}
		}
		if (!_IsActionLinks && _QuerySideLanguageDropDownList != null)
		{
			PopulateQuerySideLanguages(_QuerySideLanguageDropDownList, _SelectedWebpart.QuerySideLanguage);
		}
		base.PopulateResultsQueryOptionsSection();
	}

	private static void PopulateQuerySideLanguages(DropDownList dropDown, string selectedValue)
	{
		int result = -1;
		int.TryParse(selectedValue, out result);
		string stringByStringId = Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId("CoreResultsToolPart_FSQuerySideLanguage_BROWSER_LOCALE");
		int num = -1;
		ListItem listItem = new ListItem();
		listItem.Text = stringByStringId;
		listItem.Value = num.ToString(CultureInfo.InvariantCulture);
		dropDown.Items.Add(listItem);
		int[] queryLanguages = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.QueryLanguages;
		for (int i = 0; i < queryLanguages.Length; i++)
		{
			int num2 = queryLanguages[i];
			string queryLanguageDisplayName = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(num2);
			if (!string.IsNullOrEmpty(queryLanguageDisplayName))
			{
				ListItem listItem2 = new ListItem();
				listItem2.Text = queryLanguageDisplayName;
				listItem2.Value = num2.ToString(CultureInfo.InvariantCulture);
				if (result == num2)
				{
					listItem2.Selected = true;
				}
				dropDown.Items.Add(listItem2);
			}
		}
	}

	protected override void ApplyResultsQueryOptionsSectionChanges()
	{
		if (base.ISFast && !_IsActionLinks)
		{
			ResubmitFlag resubmitFlag = ResubmitFlag.NoResubmit;
			bool flag = _ResubmitFlagSpellcheckCheckBox.Checked;
			bool flag2 = _ResubmitFlagSpellcheckSuggestCheckBox.Checked;
			bool flag3 = _ResubmitFlagStemmingCheckBox.Checked;
			bool flag4 = flag || flag2 || flag3;
			if (flag)
			{
				resubmitFlag |= ResubmitFlag.EnableSpellcheckOnResubmit;
			}
			if (flag2)
			{
				resubmitFlag |= ResubmitFlag.EnableSpellcheckSuggestOnResubmit;
			}
			if (flag3)
			{
				resubmitFlag |= ResubmitFlag.EnableStemmingOnResubmit;
			}
			if (flag4)
			{
				resubmitFlag ^= ResubmitFlag.NoResubmit;
			}
			_SelectedWebpart.ResubmitFlag = resubmitFlag;
			try
			{
				_SelectedWebpart.SpellcheckingMode = (SpellcheckMode)Enum.Parse(typeof(SpellcheckMode), _EnableSpellcheckingDropDownList.Text);
			}
			catch (InvalidCastException ex)
			{
				ULS.SendExceptionTag(1684942954u, ULSCat.msoulscat_SEARCH_Query, ex, "{0}", "Invalid default spellcheck mode value.");
				throw new WebPartPageUserException(_InvalidDefaultSpellcheckExceptionMsgError, ex);
			}
			catch (ArgumentException ex2)
			{
				ULS.SendExceptionTag(1684942955u, ULSCat.msoulscat_SEARCH_Query, ex2, "{0}", "Invalid default spellcheck mode value.");
				throw new WebPartPageUserException(_InvalidDefaultSpellcheckExceptionMsgError, ex2);
			}
		}
		if (!_IsActionLinks && _QuerySideLanguageDropDownList != null)
		{
			_SelectedWebpart.QuerySideLanguage = _QuerySideLanguageDropDownList.SelectedValue;
		}
		base.ApplyResultsQueryOptionsSectionChanges();
	}

	protected override void AddResultsDisplayPropertySectionControls(Table SectionTable)
	{
		if (SectionTable == null)
		{
			throw new ArgumentNullException("SectionTable");
		}
		if (!base.ISFast)
		{
			_DefaultSortDropDownList = new DropDownList();
			_DefaultSortDropDownList.ToolTip = _DefaultSortDropDownListToolTip;
			AddToolPaneControl(SectionTable, _DefaultSortDropDownListLabel, _DefaultSortDropDownList, ShowDottedLine: false);
		}
		else if (!_IsActionLinks)
		{
			_EnableSimilarTypeFindCheckBox = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: true, _EnableSimilarTypeFindCheckBoxLabel, _EnableSimilarTypeFindCheckBoxTooltip);
			AddToolPaneControl(SectionTable, null, _EnableSimilarTypeFindCheckBox, ShowDottedLine: false);
			_EnableDocumentPreviewPowerPoint = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: true, _EnableDocumentPreviewLabelPowerPoint, _EnableDocumentPreviewTooltipPowerPoint);
			AddToolPaneControl(SectionTable, null, _EnableDocumentPreviewPowerPoint, ShowDottedLine: false);
			_EnableDocumentPreviewWord = SearchResultsBaseToolPart.CreateToolPaneCheckBox(ShouldBeChecked: true, _EnableDocumentPreviewLabelWord, _EnableDocumentPreviewTooltipWord);
			AddToolPaneControl(SectionTable, null, _EnableDocumentPreviewWord, ShowDottedLine: false);
			_PreviewWindowSize = new Microsoft.Office.Server.Search.WebControls.PreviewHeight();
			_PreviewWindowSize.AddToTable(SectionTable);
			_TotalNumberDocumentPreviewField = new TextBox();
			_ConcurrentNumberDocumentPreviewField = new TextBox();
			AddToolPaneControl(SectionTable, _TotalNumberDocumentPreview, _TotalNumberDocumentPreviewField, ShowDottedLine: false);
			AddToolPaneControl(SectionTable, _ConcurrentNumberDocumentPreview, _ConcurrentNumberDocumentPreviewField, ShowDottedLine: false);
		}
		else
		{
			_SortSelection = new Microsoft.Office.Server.Search.WebControls.SortSelection();
			Microsoft.Office.Server.Search.WebControls.SortProvider sortProvider = new Microsoft.Office.Server.Search.WebControls.FS14SortProvider();
			ResultSorting resultSorting = sortProvider.GetResultSorting();
			ResultSorting resultSorting2 = ResultSorting.GetResultSorting(_SelectedWebpart.SortXml);
			mergedResultSorting = sortProvider.MergeSortXml(resultSorting2, resultSorting);
			Table table = new Table();
			_SortSelection.AddToTable(table, mergedResultSorting);
			AddToolPaneControl(SectionTable, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_Sorting_Configuration), table, ShowDottedLine: false);
		}
		base.AddResultsDisplayPropertySectionControls(SectionTable);
	}

	protected override void PopulateResultsDisplayPropertiesSection()
	{
		if (!base.ISFast)
		{
			PopulateSortDropDownList();
		}
		else if (!_IsActionLinks)
		{
			if (_EnableSimilarTypeFindCheckBox != null)
			{
				_EnableSimilarTypeFindCheckBox.Checked = _SelectedWebpart.EnableSimilarFind;
			}
			if (_EnableDocumentPreviewPowerPoint != null)
			{
				_EnableDocumentPreviewPowerPoint.Checked = _SelectedWebpart.EnableDocumentPreviewPowerPoint;
			}
			if (_EnableDocumentPreviewWord != null)
			{
				_EnableDocumentPreviewWord.Checked = _SelectedWebpart.EnableDocumentPreviewWord;
			}
			if (_PreviewWindowSize != null)
			{
				_PreviewWindowSize.UseDefault = (_SelectedWebpart.PreviewWindowSize.Equals(_SelectedWebpart.PreviewWindowDefaultSize) ? true : false);
				_PreviewWindowSize.WindowHeight = _SelectedWebpart.PreviewWindowSize;
			}
			if (_TotalNumberDocumentPreviewField != null && _ConcurrentNumberDocumentPreviewField != null)
			{
				_TotalNumberDocumentPreviewField.Text = _SelectedWebpart.TotalNumberDocumentPreview;
				_ConcurrentNumberDocumentPreviewField.Text = _SelectedWebpart.ConcurrentNumberDocumentPreview;
			}
		}
		else if (_SortSelection != null)
		{
			_SortSelection.ApplyValues(mergedResultSorting);
		}
		base.PopulateResultsDisplayPropertiesSection();
	}

	protected virtual void PopulateSortDropDownList()
	{
		int selectedIndex = 0;
		int num = 0;
		if (_DefaultSortDropDownList == null)
		{
			return;
		}
		foreach (ResultsView value in Enum.GetValues(typeof(ResultsView)))
		{
			if (num == 0)
			{
				_DefaultSortDropDownList.Items.Add(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ResultsView_0));
			}
			if (num == 1)
			{
				_DefaultSortDropDownList.Items.Add(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ResultsView_1));
			}
			if (value.ToString().Equals(_SelectedWebpart.DefaultSort.ToString(), StringComparison.Ordinal))
			{
				selectedIndex = num;
			}
			num++;
		}
		_DefaultSortDropDownList.SelectedIndex = selectedIndex;
	}

	protected override void ApplyResultsDisplayPropertiesSectionChanges()
	{
		if (_DefaultSortDropDownList != null)
		{
			try
			{
				ApplySortDropDownList();
			}
			catch (InvalidCastException ex)
			{
				ULS.SendExceptionTag(1684942956u, ULSCat.msoulscat_SEARCH_Query, ex, "{0}", "Invalid default sort value.");
				throw new WebPartPageUserException(_InvalidDefaultSortExceptionMsgError, ex);
			}
			catch (ArgumentException ex2)
			{
				ULS.SendExceptionTag(1684942957u, ULSCat.msoulscat_SEARCH_Query, ex2, "{0}", "Invalid default sort value.");
				throw new WebPartPageUserException(_InvalidDefaultSortExceptionMsgError, ex2);
			}
		}
		if (base.ISFast)
		{
			if (!_IsActionLinks)
			{
				if (_EnableSimilarTypeFindCheckBox != null)
				{
					_SelectedWebpart.EnableSimilarFind = _EnableSimilarTypeFindCheckBox.Checked;
				}
				if (_EnableDocumentPreviewPowerPoint != null)
				{
					_SelectedWebpart.EnableDocumentPreviewPowerPoint = _EnableDocumentPreviewPowerPoint.Checked;
				}
				if (_EnableDocumentPreviewWord != null)
				{
					_SelectedWebpart.EnableDocumentPreviewWord = _EnableDocumentPreviewWord.Checked;
				}
				try
				{
					if (_PreviewWindowSize.UseDefault)
					{
						_SelectedWebpart.PreviewWindowSize = _SelectedWebpart.PreviewWindowDefaultSize;
					}
					else
					{
						_SelectedWebpart.PreviewWindowSize = double.Parse(_PreviewWindowSize.WindowHeight).ToString();
					}
					if (_TotalNumberDocumentPreviewField != null && _ConcurrentNumberDocumentPreviewField != null)
					{
						_SelectedWebpart.TotalNumberDocumentPreview = Convert.ToInt32(_TotalNumberDocumentPreviewField.Text, new CultureInfo("en-US")).ToString(new CultureInfo("en-US"));
						_SelectedWebpart.ConcurrentNumberDocumentPreview = Convert.ToInt32(_ConcurrentNumberDocumentPreviewField.Text, new CultureInfo("en-US")).ToString(new CultureInfo("en-US"));
					}
				}
				catch (Exception ex3)
				{
					ULS.SendExceptionTag(1684942960u, ULSCat.msoulscat_SEARCH_Query, ex3, "Invalid document preview Configuration");
					throw new WebPartPageUserException(_InvalidPreviewWindowSizeExceptionMsg, ex3);
				}
			}
			else if (_SortSelection != null)
			{
				try
				{
					ResultSorting resultSorting = _SortSelection.PopulateValues();
					_SelectedWebpart.SortXml = ResultSorting.GetResultSortingXML(resultSorting);
				}
				catch (Exception ex4)
				{
					ULS.SendExceptionTag(1684942961u, ULSCat.msoulscat_SEARCH_Query, ex4, "Invalid sorting xml format!");
					throw new WebPartPageUserException(_InvalidSortXMLFormatMsg, ex4);
				}
			}
		}
		base.ApplyResultsDisplayPropertiesSectionChanges();
	}

	protected virtual void ApplySortDropDownList()
	{
		string name = Enum.GetName(typeof(ResultsView), _DefaultSortDropDownList.SelectedIndex);
		_SelectedWebpart.DefaultSort = (ResultsView)Enum.Parse(typeof(ResultsView), name);
	}

	internal WebControl AddToolPaneControl(string label, Control newControl, bool showDottedLine)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		if (!string.IsNullOrEmpty(label))
		{
			tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionHead\">"));
			Label label2 = new Label();
			label2.Text = label;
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
		_ToolPaneTable.Rows.Add(tableRow);
		return tableRow;
	}
}
