using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents a tool part that can be used to show and modify a federated results Web Part's properties.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public abstract class SearchResultsBaseToolPart : ToolPart
{
	private SearchResultsBaseWebPart _SelectedWebpart;

	protected TextBox _ResultsPerPageTextBox;

	/// <summary>Stores the checked status of the Limit Characters In Summary check box.</summary>
	protected CheckBox _LimitCharactersInSummaryCheckBox;

	/// <summary>Stores the value specified in the Characters In Summary text box.</summary>
	protected TextBox _CharactersInSummaryTextBox;

	/// <summary>Stores the checked status of the Limit Characters In URL check box.</summary>
	protected CheckBox _LimitCharactersInUrlCheckBox;

	/// <summary>Stores the value specified in the Characters In URL text box.</summary>
	protected TextBox _CharactersInUrlTextBox;

	protected HtmlGenericControl _ResultsDisplaySection;

	protected string _ResultsDisplaySectionId;

	protected CheckBox _UseLocationVisualisation;

	protected TextBox _PropertiesToRetrieveXmlTexBox;

	internal Microsoft.Office.Server.Search.WebControls.ButtonWithEditor _XslButton;

	internal Microsoft.Office.Server.Search.WebControls.ButtonWithEditor _XslParametersButton;

	protected CheckBox _RemoveDuplicatesCheckBox;

	/// <summary>Stores the checked status of the Enable Search Term Stemming check box.</summary>
	protected CheckBox _EnableStemmingCheckBox;

	/// <summary>Stores the checked status of the Ignore Noise Words check box.</summary>
	protected CheckBox _IgnoreNoiseWordsCheckBox;

	/// <summary>Stores the fixed query specified in the Fixed Keyword Query text box.</summary>
	protected TextBox _FixedQueryTextBox;

	/// <summary>Stores the additional query terms specified in the Append Text to Query text box.</summary>
	protected TextBox _AppendedQueryTextBox;

	protected HtmlGenericControl _ResultsQueryOptionsSection;

	protected string _ResultsQueryOptionsSectionId;

	protected CheckBox _ShowMoreLinkCheckBox;

	protected HtmlGenericControl _MoreLinkSection;

	/// <summary>Stores the value specified in the More Results Link Text Label text box.</summary>
	protected TextBox _MoreLinkLabelTextBox;

	protected string _MoreLinkSectionId;

	protected string _InvalidWebpartError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_InvalidWebpart_Error);

	protected string _InvalidResultsPerPageError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_InvalidResultsPerPage_Error);

	protected string _InvalidCharactersInSummaryError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_InvalidCharactersInSummary_Error);

	protected string _InvalidCharactersInUrlError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_InvalidCharactersInUrl_Error);

	protected string _ExpandToggleSwitchTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ExpandToggleSwitch_Tooltip);

	protected string _CollapseToggleSwitchTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_CollapseToggleSwitch_Tooltip);

	protected string _ResultsDisplayViewsSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_DisplayPropertiesSection_Label);

	protected string _ResultsQueryOptionsSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRQueryOptions);

	protected string _MoreResultsLinkSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_MoreResultsSection_Label);

	protected string _ResultPerPageLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRPerPage);

	protected string _ResultsPerPageTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ResultsPerPage_ToolTip);

	protected string _LimitCharactersInSummaryCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LimitCharactersInSummary_Label);

	protected string _LimitCharactersInSummaryToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LimitCharactersInSummary_Tooltip);

	protected string _CharactersInSummaryLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_CharactersInSummary_Label);

	protected string _CharactersInSummaryToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_CharactersInSummary_Tooltip);

	protected string _LimitCharactersInUrlCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LimitCharactersInUrl_Label);

	protected string _LimitCharactersInUrlToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_LimitCharactersInUrl_Tooltip);

	protected string _CharactersInUrlLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_CharactersInUrl_Label);

	protected string _CharactersInUrlToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_CharactersInUrl_Tooltip);

	protected string _UseLocationVisualisationLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_UseLocationVisualization_Label);

	protected string _UseLocationVisualisationTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_UseLocationVisualization_Tooltip);

	protected string _PropertiesToRetrieveTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_PropertiesToRetrieve_Label);

	protected string _PropertiesToRetrieveTextBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_PropertiesToRetrieve_Tooltip);

	protected string _XslEditorLiteral = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_XslEditorLiteral);

	protected string _XslEditorDescription = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_XslEditorInstruction);

	protected string _XslEditorButtonLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_XslEditorButtonLabel);

	protected string _ParameterBindingsEditorLiteral = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ParameterBindingsEditorLiteral);

	protected string _ParameterBindingsEditorDescription = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ParameterBindingsEditorInstruction);

	protected string _ParameterBindingsEditorButtonLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ParameterBindingsEditorButtonLabel);

	protected string _RemoveDuplicatesCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRemoveDuplicates);

	protected string _RemoveDuplicatesCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRemoveDuplicates_ToolTip);

	protected string _EnableStemmingCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_EnableStemming);

	protected string _EnableStemmingCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CREnableStemming_ToolTip);

	protected string _IgnoreNoiseWordsCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_IgnoreNoiseWords_Label);

	protected string _IgnoreNoiseWordsCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_IgnoreNoiseWords_Tooltip);

	protected string _FixedQueryTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRFixedQuery);

	protected string _FixedQueryTextBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRFixedQuery_ToolTip);

	protected string _AppendedQueryTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_AppendedQuery_Label);

	protected string _AppenededQueryTextBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_AppendedQuery_Tooltip);

	protected string _ShowMoreLinkCheckBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ShowMoreLink_Label);

	protected string _ShowMoreLinkCheckBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_ShowMoreLink_Tooltip);

	protected string _MoreLinkLabelTextBoxLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRMoreLabel);

	protected string _MoreLinkLabelTextBoxTooltip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRMoreLabel_ToolTip);

	protected LocationType _LocationType;

	private bool _HasQueryOptions = true;

	/// <summary>Gets the title for this tool part.</summary>
	/// <returns>A string representing the tool part's title.</returns>
	protected abstract string ToolPartTitle { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.String" />.
	/// </returns>
	protected abstract string ToolPartQualifier { get; }

	internal bool ISFast => _LocationType == LocationType.FASTSearch;

	internal bool HasQueryOptions
	{
		get
		{
			return _HasQueryOptions;
		}
		set
		{
			_HasQueryOptions = value;
		}
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		Title = ToolPartTitle;
		_SelectedWebpart = base.ParentToolPane.SelectedWebPart as SearchResultsBaseWebPart;
		if (_SelectedWebpart == null)
		{
			throw new WebPartPageUserException(_InvalidWebpartError);
		}
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		if (!Page.ClientScript.IsStartupScriptRegistered(typeof(SearchResultsBaseToolPart), "SearchResultsBaseToolPartScripts"))
		{
			Page.ClientScript.RegisterStartupScript(typeof(SearchResultsBaseToolPart), "SearchResultsBaseToolPartScripts", GetScripts());
		}
		ApplyStateField(_ResultsDisplaySection, _ResultsDisplaySectionId, isExpandedByDefault: false);
		ApplyStateField(_ResultsQueryOptionsSection, _ResultsQueryOptionsSectionId, isExpandedByDefault: false);
		ApplyStateField(_MoreLinkSection, _MoreLinkSectionId, isExpandedByDefault: false);
		base.OnPreRender(e);
	}

	/// <param name="sectionContainerControl"></param>
	/// <param name="id"></param>
	/// <param name="isExpandedByDefault"></param>
	protected void ApplyStateField(Control sectionContainerControl, string id, bool isExpandedByDefault)
	{
		if (sectionContainerControl != null)
		{
			string text = Page.Request.Form[sectionContainerControl.ClientID + "_STATEFIELD"];
			if ("1" == text || isExpandedByDefault)
			{
				text = "1";
				Page.ClientScript.RegisterStartupScript(typeof(SearchResultsBaseToolPart), "stateFieldClick" + id, "<script type=\"text/javascript\" language=\"javascript\"> mso_onclick" + id + "();</script>", addScriptTags: false);
			}
			Page.ClientScript.RegisterHiddenField(sectionContainerControl.ClientID + "_STATEFIELD", text);
		}
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public override void ApplyChanges()
	{
		ApplyResultsDisplayPropertiesSectionChanges();
		ApplyResultsQueryOptionsSectionChanges();
		ApplyMoreResultsSectionChanges();
		base.ApplyChanges();
	}

	/// <returns>
	/// Returns <see cref="T:System.Web.UI.HtmlControls.HtmlGenericControl" />.
	/// </returns>
	/// <param name="toolPart"></param>
	/// <param name="expandToolTip"></param>
	/// <param name="collapseToolTip"></param>
	/// <param name="displayText"></param>
	/// <param name="id"></param>
	/// <param name="helpTopic"></param>
	protected static HtmlGenericControl CreateToolPartToggleSwitch(Control toolPart, string expandToolTip, string collapseToolTip, string displayText, string id, string helpTopic)
	{
		return CreateToolPartToggleSwitch(toolPart, expandToolTip, collapseToolTip, displayText, id, helpTopic, hidden: false);
	}

	protected static HtmlGenericControl CreateToolPartToggleSwitch(Control toolPart, string expandToolTip, string collapseToolTip, string displayText, string id, string helpTopic, bool hidden)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(toolPart, "toolPart");
		Table table = new Table();
		table.CellSpacing = 0;
		table.CellPadding = 0;
		table.Style.Add(HtmlTextWriterStyle.Width, "100%");
		if (hidden)
		{
			table.Visible = false;
		}
		toolPart.Controls.Add(table);
		TableRow tableRow = new TableRow();
		table.Controls.Add(tableRow);
		TableCell tableCell = new TableCell();
		tableRow.Controls.Add(tableCell);
		HtmlGenericControl htmlGenericControl = new HtmlGenericControl("div");
		htmlGenericControl.ID = id;
		if (hidden)
		{
			htmlGenericControl.Visible = false;
		}
		toolPart.Controls.Add(htmlGenericControl);
		HyperLink hyperLink = new HyperLink();
		hyperLink.ID = id + "_IMAGEANCHOR";
		hyperLink.Attributes.Add("onkeydown", "WebPartMenuKeyboardClick(this, 13, 32, event);");
		hyperLink.Attributes.Add("TabIndex", "0");
		hyperLink.Style.Add(HtmlTextWriterStyle.Cursor, "hand");
		Image image = new Image();
		image.ID = id + "_IMAGE";
		HyperLink hyperLink2 = new HyperLink();
		hyperLink2.Attributes.Add("onkeydown", "MSOMenu_KeyboardClick(this, 13, 32);");
		hyperLink2.Attributes.Add("TabIndex", "-1");
		hyperLink2.ID = id + "_ANCHOR";
		hyperLink2.Style.Add(HtmlTextWriterStyle.Cursor, "hand");
		string text = " &nbsp;" + SPHttpUtility.HtmlEncode(displayText);
		hyperLink2.Text = text;
		Table table2 = new Table();
		TableRow tableRow2 = new TableRow();
		TableCell tableCell2 = new TableCell();
		TableCell tableCell3 = new TableCell();
		table2.Width = Unit.Percentage(100.0);
		table2.CellSpacing = 0;
		table2.CellPadding = 0;
		tableCell.Controls.Add(table2);
		table2.Controls.Add(tableRow2);
		tableRow2.Controls.Add(tableCell2);
		tableRow2.Controls.Add(tableCell3);
		HtmlGenericControl htmlGenericControl2 = new HtmlGenericControl("div");
		htmlGenericControl2.Attributes.Add("class", "UserSectionTitle");
		tableCell2.Controls.Add(htmlGenericControl2);
		htmlGenericControl2.Controls.Add(hyperLink);
		hyperLink.Controls.Add(new LiteralControl("&nbsp;"));
		hyperLink.Controls.Add(image);
		hyperLink.Controls.Add(new LiteralControl("&nbsp;"));
		htmlGenericControl2.Controls.Add(hyperLink2);
		if (!string.IsNullOrEmpty(helpTopic))
		{
			HtmlGenericControl htmlGenericControl3 = new HtmlGenericControl("div");
			htmlGenericControl3.Attributes.Add("class", "UserSectionTitle");
			tableCell3.Controls.Add(htmlGenericControl3);
			if (string.Compare(SPResource.GetString("AlignRight"), "Right", StringComparison.OrdinalIgnoreCase) == 0)
			{
				tableCell3.HorizontalAlign = HorizontalAlign.Right;
			}
			else
			{
				tableCell3.HorizontalAlign = HorizontalAlign.Left;
			}
			HyperLink hyperLink3 = new HyperLink();
			hyperLink3.NavigateUrl = "javascript:HelpWindowKey('" + helpTopic + "');";
			hyperLink3.Text = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsBaseToolPart_Help_Text));
			htmlGenericControl3.Controls.Add(hyperLink3);
		}
		hyperLink.Attributes.Add("name", hyperLink.ClientID);
		image.Attributes.Add("name", image.ClientID);
		string script = string.Format(CultureInfo.InvariantCulture, "function mso_onclick{0}() {{ MSOTlPn_ToggleDisplay('{1}', '{2}', '{3}', '{4}', '{5}', '{6}'); }}", id, SPHttpUtility.EcmaScriptStringLiteralEncode(htmlGenericControl.ClientID), SPHttpUtility.EcmaScriptStringLiteralEncode(image.ClientID), SPHttpUtility.EcmaScriptStringLiteralEncode(hyperLink2.ClientID), SPHttpUtility.EcmaScriptStringLiteralEncode(expandToolTip), SPHttpUtility.EcmaScriptStringLiteralEncode(collapseToolTip), SPHttpUtility.EcmaScriptStringLiteralEncode(hyperLink.ClientID));
		toolPart.Page.ClientScript.RegisterClientScriptBlock(typeof(SearchResultsBaseToolPart), "mso_onclick" + id, script, addScriptTags: true);
		hyperLink.Attributes.Add("onclick", "javascript:mso_onclick" + id + "();");
		hyperLink2.Attributes.Add("onclick", "javascript:mso_onclick" + id + "();");
		hyperLink2.Attributes.Add("title", expandToolTip);
		image.Attributes.Add("alt", expandToolTip);
		image.ImageUrl = "/_layouts/images/TPMax2.gif";
		htmlGenericControl.Style.Add(HtmlTextWriterStyle.Display, "none");
		return htmlGenericControl;
	}

	protected override void CreateChildControls()
	{
		IdentifyAndSetLocationType();
		CreateResultsDisplayPropertiesSection();
		PopulateResultsDisplayPropertiesSection();
		CreateResultsQueryOptionsSection();
		PopulateResultsQueryOptionsSection();
		CreateMoreResultsSection();
		PopulateMoreResultsSection();
		base.CreateChildControls();
	}

	internal void IdentifyAndSetLocationType()
	{
		object selectedWebPart = base.ParentToolPane.SelectedWebPart;
		string text = null;
		if (selectedWebPart is CoreResultsWebPart)
		{
			text = ((CoreResultsWebPart)selectedWebPart).Location;
		}
		if (!string.IsNullOrEmpty(text))
		{
			new Microsoft.Office.Server.Search.Query.FullResultLocationList();
			LocationConfiguration configuration = null;
			if (!Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations.TryGetLocationConfigurationByInternalName(text, out configuration))
			{
				ULS.SendTraceTag(1684944229u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchResultsBaseToolpart: Couldnt find location with internal name {0}", text);
			}
			else
			{
				Location location = new Location(text, (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current));
				_LocationType = location.Config.Type;
			}
		}
	}

	protected virtual void CreateResultsDisplayPropertiesSection()
	{
		Table table = CreateSectionTable();
		AddResultsDisplayPropertySectionControls(table);
		_ResultsDisplaySectionId = ToolPartQualifier + "_ResultsDisplaySection";
		_ResultsDisplaySection = CreateToolPartToggleSwitch(this, string.Format(_ExpandToggleSwitchTooltip, _ResultsDisplayViewsSectionLabel), string.Format(_CollapseToggleSwitchTooltip, _ResultsDisplayViewsSectionLabel), _ResultsDisplayViewsSectionLabel, _ResultsDisplaySectionId, null, !HasQueryOptions);
		_ResultsDisplaySection.Controls.Add(table);
	}

	/// <param name="SectionTable"></param>
	protected virtual void AddResultsDisplayPropertySectionControls(Table SectionTable)
	{
		AddOOBResultsDisplayPropertySectionControls(SectionTable);
	}

	protected virtual void PopulateResultsDisplayPropertiesSection()
	{
		if (_ResultsPerPageTextBox == null)
		{
			ULS.SendTraceTag(1684944230u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_ResultsPerPageTextBox is null. Not populating this section.");
			return;
		}
		_ResultsPerPageTextBox.Text = _SelectedWebpart.ResultsPerPage.ToString(CultureInfo.InvariantCulture);
		if (_LimitCharactersInSummaryCheckBox == null || _CharactersInSummaryTextBox == null)
		{
			ULS.SendTraceTag(1684944231u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_LimitCharactersInSummaryCheckBox or _CharactersInSummaryTextBox is null. Not populating this section.");
			return;
		}
		int charactersInSummary = _SelectedWebpart.CharactersInSummary;
		_LimitCharactersInSummaryCheckBox.Checked = charactersInSummary >= 0;
		_LimitCharactersInSummaryCheckBox.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_CharactersInSummaryTextBox.ClientID) + "', !this.checked);";
		_CharactersInSummaryTextBox.Enabled = _LimitCharactersInSummaryCheckBox.Checked;
		if (_LimitCharactersInSummaryCheckBox.Checked)
		{
			_CharactersInSummaryTextBox.Text = charactersInSummary.ToString(CultureInfo.InvariantCulture);
		}
		if (_LimitCharactersInUrlCheckBox == null || _CharactersInUrlTextBox == null)
		{
			ULS.SendTraceTag(1684944232u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_LimitCharactersInUrlCheckBox or _CharactersInUrlTextBox is null. Not populating this section.");
			return;
		}
		int charactersInUrl = _SelectedWebpart.CharactersInUrl;
		_LimitCharactersInUrlCheckBox.Checked = charactersInUrl >= 0;
		_LimitCharactersInUrlCheckBox.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_CharactersInUrlTextBox.ClientID) + "', !this.checked);";
		_CharactersInUrlTextBox.Enabled = _LimitCharactersInUrlCheckBox.Checked;
		if (_LimitCharactersInUrlCheckBox.Checked)
		{
			_CharactersInUrlTextBox.Text = charactersInUrl.ToString(CultureInfo.InvariantCulture);
		}
		if (_UseLocationVisualisation == null || _PropertiesToRetrieveXmlTexBox == null || _XslButton == null || _XslParametersButton == null)
		{
			ULS.SendTraceTag(1684944233u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "One of the location visualization control is null. Not populating this section.");
			return;
		}
		_UseLocationVisualisation.Checked = _SelectedWebpart.UseLocationVisualization;
		_UseLocationVisualisation.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_PropertiesToRetrieveXmlTexBox.ClientID) + "', this.checked);SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_XslButton.ClientID) + "', this.checked);SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_XslParametersButton.ClientID) + "', this.checked);";
		_PropertiesToRetrieveXmlTexBox.Text = _SelectedWebpart.PropertiesToRetrieve;
		_PropertiesToRetrieveXmlTexBox.Enabled = !_UseLocationVisualisation.Checked;
		_XslButton.EditorValue = _SelectedWebpart.Xsl;
		_XslButton.Enabled = !_UseLocationVisualisation.Checked;
		_XslParametersButton.EditorValue = _SelectedWebpart.ParameterBindings;
		_XslParametersButton.Enabled = !_UseLocationVisualisation.Checked;
	}

	protected virtual void ApplyResultsDisplayPropertiesSectionChanges()
	{
		if (_ResultsPerPageTextBox != null)
		{
			try
			{
				_SelectedWebpart.ResultsPerPage = Convert.ToInt16(_ResultsPerPageTextBox.Text);
			}
			catch (InvalidCastException ex)
			{
				ULS.SendTraceTag(1684944234u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Invalid results per page value: {0}", ex.ToString());
				throw new WebPartPageUserException(_InvalidResultsPerPageError, ex);
			}
		}
		if (_LimitCharactersInSummaryCheckBox != null && _CharactersInSummaryTextBox != null && _LimitCharactersInSummaryCheckBox.Checked)
		{
			try
			{
				_SelectedWebpart.CharactersInSummary = Convert.ToInt32(_CharactersInSummaryTextBox.Text);
			}
			catch (InvalidCastException ex2)
			{
				ULS.SendTraceTag(1684944235u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Invalid characters in summary value: {0}", ex2.ToString());
				throw new WebPartPageUserException(_InvalidCharactersInSummaryError, ex2);
			}
		}
		if (_LimitCharactersInUrlCheckBox != null && _CharactersInUrlTextBox != null && _LimitCharactersInUrlCheckBox.Checked)
		{
			try
			{
				_SelectedWebpart.CharactersInUrl = Convert.ToInt32(_CharactersInUrlTextBox.Text);
			}
			catch (InvalidCastException ex3)
			{
				ULS.SendTraceTag(1684944236u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Invalid characters in url value: {0}", ex3.ToString());
				throw new WebPartPageUserException(_InvalidCharactersInUrlError, ex3);
			}
		}
		if (_UseLocationVisualisation != null)
		{
			_SelectedWebpart.UseLocationVisualization = _UseLocationVisualisation.Checked;
		}
		if (_PropertiesToRetrieveXmlTexBox != null)
		{
			_SelectedWebpart.PropertiesToRetrieve = _PropertiesToRetrieveXmlTexBox.Text;
		}
		if (_XslButton != null)
		{
			_SelectedWebpart.Xsl = _XslButton.EditorValue;
		}
		if (_XslParametersButton != null)
		{
			_SelectedWebpart.ParameterBindings = _XslParametersButton.EditorValue;
		}
	}

	protected virtual void CreateResultsQueryOptionsSection()
	{
		Table table = CreateSectionTable();
		AddResultsQueryOptionsSectionControls(table);
		_ResultsQueryOptionsSectionId = ToolPartQualifier + "_ResultsQueryOptionsSection";
		_ResultsQueryOptionsSection = CreateToolPartToggleSwitch(this, string.Format(_ExpandToggleSwitchTooltip, _ResultsQueryOptionsSectionLabel), string.Format(_CollapseToggleSwitchTooltip, _ResultsQueryOptionsSectionLabel), _ResultsQueryOptionsSectionLabel, _ResultsQueryOptionsSectionId, null, !HasQueryOptions);
		_ResultsQueryOptionsSection.Controls.Add(table);
	}

	/// <param name="SectionTable"></param>
	protected virtual void AddResultsQueryOptionsSectionControls(Table SectionTable)
	{
		AddOOBResultsQueryOptionsSectionControls(SectionTable);
	}

	protected virtual void ApplyResultsQueryOptionsSectionChanges()
	{
		if (_RemoveDuplicatesCheckBox != null)
		{
			_SelectedWebpart.RemoveDuplicates = _RemoveDuplicatesCheckBox.Checked;
		}
		if (_EnableStemmingCheckBox != null)
		{
			_SelectedWebpart.EnableStemming = _EnableStemmingCheckBox.Checked;
		}
		if (!ISFast && _IgnoreNoiseWordsCheckBox != null)
		{
			_SelectedWebpart.IgnoreNoise = _IgnoreNoiseWordsCheckBox.Checked;
		}
		if (_FixedQueryTextBox != null)
		{
			_SelectedWebpart.FixedQuery = _FixedQueryTextBox.Text;
		}
		if (_AppendedQueryTextBox != null)
		{
			_SelectedWebpart.AppendedQuery = _AppendedQueryTextBox.Text;
		}
	}

	protected virtual void PopulateResultsQueryOptionsSection()
	{
		if (_RemoveDuplicatesCheckBox != null)
		{
			_RemoveDuplicatesCheckBox.Checked = _SelectedWebpart.RemoveDuplicates;
		}
		if (_EnableStemmingCheckBox != null)
		{
			_EnableStemmingCheckBox.Checked = _SelectedWebpart.EnableStemming;
		}
		if (!ISFast && _IgnoreNoiseWordsCheckBox != null)
		{
			_IgnoreNoiseWordsCheckBox.Checked = _SelectedWebpart.IgnoreNoise;
		}
		if (_FixedQueryTextBox != null)
		{
			_FixedQueryTextBox.Text = _SelectedWebpart.FixedQuery;
		}
		if (_AppendedQueryTextBox != null)
		{
			_AppendedQueryTextBox.Text = _SelectedWebpart.AppendedQuery;
		}
	}

	protected virtual void CreateMoreResultsSection()
	{
		Table table = CreateSectionTable();
		AddResultsMoreResultsSectionControls(table);
		_MoreLinkSectionId = ToolPartQualifier + "_MoreResultsSection";
		_MoreLinkSection = CreateToolPartToggleSwitch(this, string.Format(_ExpandToggleSwitchTooltip, _MoreResultsLinkSectionLabel), string.Format(_CollapseToggleSwitchTooltip, _MoreResultsLinkSectionLabel), _MoreResultsLinkSectionLabel, _MoreLinkSectionId, null, !HasQueryOptions);
		_MoreLinkSection.Controls.Add(table);
	}

	/// <param name="SectionTable"></param>
	protected virtual void AddResultsMoreResultsSectionControls(Table SectionTable)
	{
		AddOOBMoreResultsSectionControls(SectionTable);
	}

	protected virtual void PopulateMoreResultsSection()
	{
		if (_ShowMoreLinkCheckBox == null || _MoreLinkLabelTextBox == null)
		{
			ULS.SendTraceTag(1684944237u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_MoreLinkLabelTextBox or _ShowMoreLinkCheckBox is null. Skipping populating this section");
			return;
		}
		_ShowMoreLinkCheckBox.Checked = _SelectedWebpart.ShowMoreLink;
		_MoreLinkLabelTextBox.Text = (string.IsNullOrEmpty(_SelectedWebpart.MoreLinkLabel) ? string.Empty : _SelectedWebpart.MoreLinkLabel);
		_MoreLinkLabelTextBox.Enabled = _SelectedWebpart.ShowMoreLink;
		_ShowMoreLinkCheckBox.Attributes["onClick"] = "SetDisabledProperty('" + SPHttpUtility.EcmaScriptStringLiteralEncode(_MoreLinkLabelTextBox.ClientID) + "', !this.checked);";
	}

	protected virtual void ApplyMoreResultsSectionChanges()
	{
		if (_ShowMoreLinkCheckBox != null && _MoreLinkLabelTextBox != null)
		{
			_SelectedWebpart.ShowMoreLink = _ShowMoreLinkCheckBox.Checked;
			_SelectedWebpart.MoreLinkLabel = _MoreLinkLabelTextBox.Text;
		}
	}

	internal static Table CreateSectionTable()
	{
		Table table = new Table();
		table.CellPadding = 2;
		table.CellSpacing = 2;
		table.Style["border-collapse"] = "collapse";
		return table;
	}

	internal static CheckBox CreateToolPaneCheckBox(bool ShouldBeChecked, string Label, string ToolTip)
	{
		CheckBox checkBox = new CheckBox();
		checkBox.Text = SPHttpUtility.HtmlEncode(Label);
		checkBox.Checked = ShouldBeChecked;
		checkBox.ToolTip = SPHttpUtility.NoEncode(ToolTip);
		return checkBox;
	}

	internal void AddToolPaneControl(Table SectionTable, string LabelText, Control NewControl, bool ShowDottedLine)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		if (!string.IsNullOrEmpty(LabelText))
		{
			tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionHead\">"));
			Label label = new Label();
			label.Text = SPHttpUtility.HtmlEncode(LabelText);
			tableCell.Controls.Add(label);
			tableCell.Controls.Add(new LiteralControl("</div>"));
		}
		tableCell.Controls.Add(new LiteralControl("<div class=\"UserSectionBody\"><nobr>"));
		tableCell.Controls.Add(NewControl);
		tableCell.Controls.Add(new LiteralControl("</nobr></div>"));
		if (ShowDottedLine)
		{
			tableCell.Controls.Add(new LiteralControl("<div style='width:100%' class='UserDottedLine'></div>"));
		}
		tableRow.Cells.Add(tableCell);
		SectionTable.Rows.Add(tableRow);
	}

	internal void AddOOBResultsDisplayPropertySectionControls(Table SectionTable)
	{
		if (SectionTable == null)
		{
			throw new ArgumentNullException("SectionTable");
		}
		_ResultsPerPageTextBox = new TextBox();
		_ResultsPerPageTextBox.MaxLength = 2;
		_ResultsPerPageTextBox.ToolTip = _ResultsPerPageTooltip;
		AddToolPaneControl(SectionTable, _ResultPerPageLabel, _ResultsPerPageTextBox, ShowDottedLine: false);
		_LimitCharactersInSummaryCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _LimitCharactersInSummaryCheckBoxLabel, _LimitCharactersInSummaryToolTip);
		AddToolPaneControl(SectionTable, null, _LimitCharactersInSummaryCheckBox, ShowDottedLine: false);
		_CharactersInSummaryTextBox = new TextBox();
		_CharactersInSummaryTextBox.ToolTip = _CharactersInSummaryToolTip;
		_CharactersInSummaryTextBox.MaxLength = 5;
		AddToolPaneControl(SectionTable, _CharactersInSummaryLabel, _CharactersInSummaryTextBox, ShowDottedLine: false);
		_LimitCharactersInUrlCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _LimitCharactersInUrlCheckBoxLabel, _LimitCharactersInUrlToolTip);
		AddToolPaneControl(SectionTable, null, _LimitCharactersInUrlCheckBox, ShowDottedLine: false);
		_CharactersInUrlTextBox = new TextBox();
		_CharactersInUrlTextBox.ToolTip = _CharactersInUrlToolTip;
		_CharactersInUrlTextBox.MaxLength = 4;
		AddToolPaneControl(SectionTable, _CharactersInUrlLabel, _CharactersInUrlTextBox, ShowDottedLine: false);
		_UseLocationVisualisation = CreateToolPaneCheckBox(ShouldBeChecked: false, _UseLocationVisualisationLabel, _UseLocationVisualisationTooltip);
		AddToolPaneControl(SectionTable, null, _UseLocationVisualisation, ShowDottedLine: false);
		_PropertiesToRetrieveXmlTexBox = new TextBox();
		_PropertiesToRetrieveXmlTexBox.ToolTip = _PropertiesToRetrieveTextBoxTooltip;
		AddToolPaneControl(SectionTable, _PropertiesToRetrieveTextBoxLabel, _PropertiesToRetrieveXmlTexBox, ShowDottedLine: false);
		_XslButton = new Microsoft.Office.Server.Search.WebControls.ButtonWithEditor();
		_XslButton.Title = _XslEditorLiteral;
		_XslButton.Description = _XslEditorDescription;
		_XslButton.Text = _XslEditorButtonLabel;
		_XslButton.EditorValueIdSuffix = "Xsl";
		AddToolPaneControl(SectionTable, string.Empty, _XslButton, ShowDottedLine: false);
		_XslParametersButton = new Microsoft.Office.Server.Search.WebControls.ButtonWithEditor();
		_XslParametersButton.Title = _ParameterBindingsEditorLiteral;
		_XslParametersButton.Description = _ParameterBindingsEditorDescription;
		_XslParametersButton.Text = _ParameterBindingsEditorButtonLabel;
		_XslParametersButton.EditorValueIdSuffix = "PB";
		AddToolPaneControl(SectionTable, string.Empty, _XslParametersButton, ShowDottedLine: false);
	}

	internal void AddOOBResultsQueryOptionsSectionControls(Table SectionTable)
	{
		_RemoveDuplicatesCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _RemoveDuplicatesCheckBoxLabel, _RemoveDuplicatesCheckBoxTooltip);
		AddToolPaneControl(SectionTable, null, _RemoveDuplicatesCheckBox, ShowDottedLine: false);
		_EnableStemmingCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _EnableStemmingCheckBoxLabel, _EnableStemmingCheckBoxTooltip);
		AddToolPaneControl(SectionTable, null, _EnableStemmingCheckBox, ShowDottedLine: false);
		if (!ISFast)
		{
			_IgnoreNoiseWordsCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _IgnoreNoiseWordsCheckBoxLabel, _IgnoreNoiseWordsCheckBoxTooltip);
			AddToolPaneControl(SectionTable, null, _IgnoreNoiseWordsCheckBox, ShowDottedLine: false);
		}
		_FixedQueryTextBox = new TextBox();
		_FixedQueryTextBox.ToolTip = _FixedQueryTextBoxTooltip;
		AddToolPaneControl(SectionTable, _FixedQueryTextBoxLabel, _FixedQueryTextBox, ShowDottedLine: false);
		_AppendedQueryTextBox = new TextBox();
		_AppendedQueryTextBox.ToolTip = _AppenededQueryTextBoxTooltip;
		AddToolPaneControl(SectionTable, _AppendedQueryTextBoxLabel, _AppendedQueryTextBox, ShowDottedLine: false);
	}

	internal void AddOOBMoreResultsSectionControls(Table SectionTable)
	{
		_ShowMoreLinkCheckBox = CreateToolPaneCheckBox(ShouldBeChecked: false, _ShowMoreLinkCheckBoxLabel, _ShowMoreLinkCheckBoxTooltip);
		AddToolPaneControl(SectionTable, null, _ShowMoreLinkCheckBox, ShowDottedLine: false);
		_MoreLinkLabelTextBox = new TextBox();
		_MoreLinkLabelTextBox.ToolTip = _MoreLinkLabelTextBoxTooltip;
		AddToolPaneControl(SectionTable, _MoreLinkLabelTextBoxLabel, _MoreLinkLabelTextBox, ShowDottedLine: false);
	}

	private string GetScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n<script type=\"text/javascript\" language=\"javascript\">\r\nfunction SetDisabledProperty(ctlId, value)\r\n{\r\n   if (ctlId == null)\r\n     return;\r\n   var ctrl = document.getElementById(ctlId);\r\n   if (ctrl == null)\r\n     return;\r\n   ctrl.disabled = value;\r\n}\r\n</script>\r\n            ");
		return stringBuilder.ToString();
	}

	protected SearchResultsBaseToolPart()
	{
	}
}
