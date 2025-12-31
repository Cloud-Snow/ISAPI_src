using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageResultBlock : SearchObjectAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected DropDownList languagesDropDownList;

	protected TextBox blockTitle;

	protected RadioButton resultBlockAsBestBet;

	protected RadioButton resultBlockRanked;

	protected TextBox queryTemplate;

	protected RadioButton noMoreLink;

	protected RadioButton moreLink;

	protected TextBox moreLinkUrl;

	protected TextBox groupTemplateUrl;

	protected TextBox itemTemplateUrl;

	protected DropDownList itemTemplateDropDownList;

	protected DropDownList groupTemplateDropDownList;

	protected Label groupTemplateLabel;

	protected Label groupTemplateUrlLabel;

	protected Label itemTemplateUrlLabel;

	protected Label itemTemplateLabel;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator blockTitleValidator;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator moreLinkUrlValidator;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator groupTemplateUrlValidator;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator itemTemplateUrlValidator;

	protected DropDownList resultSourceList;

	protected DropDownList itemsDropDownList;

	protected RadioButton newRoutingLabelRB;

	protected RadioButton existingRoutingLabelRB;

	protected TextBox newRoutingLabel;

	protected DropDownList existingRoutingLabelList;

	protected PageLevelError pageLevelError;

	protected HiddenField resultBlock;

	protected HiddenField blockId;

	protected HiddenField builderReturnData;

	protected HiddenField languageTitles;

	protected HiddenField pageLevel;

	protected Button btnCancel;

	protected Button btnOk;

	protected Button btnLaunchQueryBuilder;

	private bool _IsInitialized;

	private Microsoft.Office.Server.Search.Administration.ResultBlockData ResultBlockData { get; set; }

	private Microsoft.Office.Server.Search.Administration.QueryBuilderState QueryBuilderState { get; set; }

	private Microsoft.Office.Server.Search.Internal.UI.ResultBlockPageParametersReader ParmeterReader { get; set; }

	private SearchServiceApplicationProxy SearchServiceApplicationProxy { get; set; }

	private int SSAInstallLanguageLCID { get; set; }

	private List<int> SSAInstalledLanguages { get; set; }

	private void DisplayError(string message)
	{
		pageLevelError.ErrorText = message;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (ParmeterReader.ViewMode)
		{
			blockTitle.Enabled = false;
			resultBlockAsBestBet.Enabled = false;
			resultBlockRanked.Enabled = false;
			queryTemplate.Enabled = false;
			noMoreLink.Enabled = false;
			moreLink.Enabled = false;
			moreLinkUrl.Enabled = false;
			groupTemplateUrl.Enabled = false;
			itemTemplateUrl.Enabled = false;
			groupTemplateDropDownList.Enabled = false;
			itemTemplateDropDownList.Enabled = false;
			blockTitleValidator.Enabled = false;
			moreLinkUrlValidator.Enabled = false;
			groupTemplateUrlValidator.Enabled = false;
			itemTemplateUrlValidator.Enabled = false;
			resultSourceList.Enabled = false;
			itemsDropDownList.Enabled = false;
			newRoutingLabelRB.Enabled = false;
			existingRoutingLabelRB.Enabled = false;
			newRoutingLabel.Enabled = false;
			existingRoutingLabelList.Enabled = false;
			btnLaunchQueryBuilder.Enabled = false;
			btnOk.Visible = false;
			btnCancel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_OK_ButtonText);
		}
		string scriptLiteralToEncode = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_ResultSourceMissingError);
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__MANAGERESULTBLOCK__", "\r\nfunction HandleMissingResultSource(resultSourceDDL, show)\r\n{\r\n   var missingSource = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "';\r\n   if (resultSourceDDL == null)\r\n      return;\r\n   var errorRow = document.getElementById('resultSourceErrorRow');\r\n   if (show)\r\n   {\r\n      errorRow.style.display = 'table-row';\r\n      resultSourceDDL.selectedIndex = -1;\r\n   }\r\n   else\r\n      errorRow.style.display = 'none';\r\n}\r\n");
	}

	protected override void OnLoad(EventArgs e)
	{
		EnsureInitialized();
		base.OnLoad(e);
		if (base.IsPostBack)
		{
			return;
		}
		LoadLanguagesList();
		LoadResultSources();
		LoadItemsList();
		LoadItemTemplatesData();
		LoadGroupTemplatesData();
		AttachDefaultEnterHandlerForControls();
		bool flag = LoadExistingRoutingLabels();
		existingRoutingLabelRB.Enabled = flag;
		existingRoutingLabelList.Enabled = flag;
		existingRoutingLabelRB.Checked = false;
		newRoutingLabelRB.Checked = false;
		newRoutingLabel.Enabled = false;
		existingRoutingLabelList.Enabled = false;
		newRoutingLabelRB.Attributes.Add("onclick", "OnRoutingLabelRBClick()");
		existingRoutingLabelRB.Attributes.Add("onclick", "OnRoutingLabelRBClick()");
		pageLevel.Value = SearchObjectAdminPageBase.LevelParameterValues[_PageLevel ?? SearchObjectLevel.Ssa];
		noMoreLink.Attributes.Add("onclick", "ToggleMoreLinkCheckBoxes();");
		moreLink.Attributes.Add("onclick", "ToggleMoreLinkCheckBoxes();");
		if (ResultBlockData == null)
		{
			ResultBlockData = new Microsoft.Office.Server.Search.Administration.ResultBlockData();
			ResultBlockData.Id = Guid.NewGuid();
			string text = "{subjectTerms}";
			string defaultLanguageString = string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_QueryRuleDefaultResultBlockTitle_Text), new object[1] { text });
			ResultBlockData.Title = new MultiLingualString<Microsoft.Office.Server.Search.Administration.ResultBlockData>(256, SSAInstallLanguageLCID, ResultBlockData);
			ResultBlockData.Title.DefaultLanguageString = defaultLanguageString;
			ResultBlockData.QueryTransform = new QueryTransform(null);
			ResultBlockData.QueryTransform.QueryTemplate = text;
			ResultBlockData.GroupTemplateUrl = "~sitecollection/_catalogs/masterpage/Display Templates/Search/Group_Default.js";
			ResultBlockData.ItemTemplateUrl = string.Empty;
			ResultBlockData.QueryTransform.OverrideProperties = new QueryTransformProperties();
			ResultBlockData.QueryTransform.OverrideProperties["RowLimit"] = 2;
			ResultBlockData.PromotedBlock = false;
			ResultBlockData.ShowMoreLink = false;
			ResultBlockData.MoreLinkUrl = string.Empty;
			string valueToEncode = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeResultBlock(new Microsoft.Office.Server.Search.Administration.ResultBlockData[1] { ResultBlockData });
			resultBlock.Value = SPHttpUtility.NoEncode(valueToEncode);
			blockId.Value = SPHttpUtility.NoEncode(ResultBlockData.Id.ToString());
		}
		if (ResultBlockData != null)
		{
			blockTitle.Text = SPHttpUtility.NoEncode(ResultBlockData.Title.DefaultLanguageString);
			if (ResultBlockData.QueryTransform != null)
			{
				queryTemplate.Text = SPHttpUtility.NoEncode(ResultBlockData.QueryTransform.QueryTemplate);
				resultSourceList.SelectedValue = ResultBlockData.QueryTransform.SourceId.ToString();
				if (ResultBlockData.QueryTransform.OverrideProperties.ContainsKey("RowLimit"))
				{
					int num = (int)ResultBlockData.QueryTransform.OverrideProperties["RowLimit"];
					itemsDropDownList.SelectedIndex = ((num <= 0) ? 1 : (num - 1));
				}
			}
			groupTemplateUrl.Text = SPHttpUtility.NoEncode(ResultBlockData.GroupTemplateUrl);
			itemTemplateUrl.Text = SPHttpUtility.NoEncode(ResultBlockData.ItemTemplateUrl);
			resultBlockAsBestBet.Checked = ResultBlockData.PromotedBlock;
			resultBlockRanked.Checked = !ResultBlockData.PromotedBlock;
			noMoreLink.Checked = !ResultBlockData.ShowMoreLink;
			moreLink.Checked = ResultBlockData.ShowMoreLink;
			moreLinkUrl.Enabled = moreLink.Checked;
			moreLinkUrl.Text = ((ResultBlockData.ShowMoreLink && !string.IsNullOrEmpty(ResultBlockData.MoreLinkUrl)) ? SPHttpUtility.NoEncode(ResultBlockData.MoreLinkUrl) : string.Empty);
			if (string.IsNullOrWhiteSpace(ResultBlockData.ResultTableType))
			{
				newRoutingLabel.Enabled = false;
			}
			else
			{
				existingRoutingLabelRB.Checked = true;
				existingRoutingLabelRB.Enabled = true;
				existingRoutingLabelList.Enabled = true;
				ListItem listItem = existingRoutingLabelList.Items.FindByValue(ResultBlockData.ResultTableType.Trim());
				if (listItem != null)
				{
					existingRoutingLabelList.SelectedValue = ResultBlockData.ResultTableType.Trim();
				}
				else
				{
					if (!flag)
					{
						existingRoutingLabelList.Items.Clear();
					}
					existingRoutingLabelList.Items.Add(new ListItem(ResultBlockData.ResultTableType.Trim(), ResultBlockData.ResultTableType.Trim()));
					existingRoutingLabelList.SelectedValue = ResultBlockData.ResultTableType.Trim();
				}
			}
			QueryBuilderState = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.CreateQueryBuilderState(ResultBlockData.QueryTransform, Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.ResultBlockQuery);
		}
		languagesDropDownList.Attributes.Add("onfocus", "javascript:SaveLanguageSelection(this)");
		if (ParmeterReader.ResultBlockId.HasValue && !ParmeterReader.ViewMode)
		{
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_EditPageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_EditPageTitle_Text));
		}
		else if (ParmeterReader.ResultBlockId.HasValue && ParmeterReader.ViewMode)
		{
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_ViewPageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_ViewPageTitle_Text));
		}
		if (!base.IsPostBack)
		{
			blockTitle.Focus();
		}
	}

	private void AttachDefaultEnterHandlerForControls()
	{
		string value = "return ExecuteDefaultButtonClick(" + (ParmeterReader.ViewMode ? "true" : "false") + ");";
		blockTitle.Attributes.Add("onkeypress", value);
		resultBlockAsBestBet.Attributes.Add("onkeypress", value);
		resultBlockRanked.Attributes.Add("onkeypress", value);
		queryTemplate.Attributes.Add("onkeypress", value);
		noMoreLink.Attributes.Add("onkeypress", value);
		moreLink.Attributes.Add("onkeypress", value);
		moreLinkUrl.Attributes.Add("onkeypress", value);
		groupTemplateUrl.Attributes.Add("onkeypress", value);
		itemTemplateUrl.Attributes.Add("onkeypress", value);
		itemTemplateDropDownList.Attributes.Add("onkeypress", value);
		groupTemplateDropDownList.Attributes.Add("onkeypress", value);
		resultSourceList.Attributes.Add("onkeypress", value);
		itemsDropDownList.Attributes.Add("onkeypress", value);
		newRoutingLabelRB.Attributes.Add("onkeypress", value);
		existingRoutingLabelRB.Attributes.Add("onkeypress", value);
		newRoutingLabel.Attributes.Add("onkeypress", value);
		existingRoutingLabelList.Attributes.Add("onkeypress", value);
	}

	private void LoadLanguagesList()
	{
		foreach (int sSAInstalledLanguage in SSAInstalledLanguages)
		{
			string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(sSAInstalledLanguage);
			if (sSAInstalledLanguage == SSAInstallLanguageLCID)
			{
				text = text + " " + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_QueryRuleLanguageDefaultLabel_Text);
			}
			languagesDropDownList.Items.Add(new ListItem(text, sSAInstalledLanguage.ToString()));
		}
		languagesDropDownList.SelectedIndex = SSAInstalledLanguages.IndexOf(SSAInstallLanguageLCID);
		if (languagesDropDownList.SelectedIndex < 0)
		{
			languagesDropDownList.SelectedIndex = 0;
		}
	}

	private bool LoadExistingRoutingLabels()
	{
		SearchObjectFilter searchObjectFilter = new SearchObjectFilter(_PageOwner);
		searchObjectFilter.IncludeHigherLevel = true;
		QueryRuleManager queryRuleManager = null;
		queryRuleManager = ((_PageLevel != SearchObjectLevel.Ssa) ? new QueryRuleManager(_SearchApplication as SearchServiceApplicationProxy) : new QueryRuleManager(_SearchApplication as SearchServiceApplication));
		QueryRuleCollection queryRules = queryRuleManager.GetQueryRules(searchObjectFilter);
		ListItem item = new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_NoExistingLabels_Text), "NoRule");
		HashSet<string> hashSet = new HashSet<string>();
		if (queryRules == null || queryRules.Count == 0)
		{
			existingRoutingLabelList.Items.Add(item);
			return false;
		}
		foreach (QueryRule item2 in queryRules)
		{
			if (item2.CreateResultBlockActions == null || item2.CreateResultBlockActions.Count <= 0)
			{
				continue;
			}
			foreach (CreateResultBlockAction createResultBlockAction in item2.CreateResultBlockActions)
			{
				if (!string.IsNullOrWhiteSpace(createResultBlockAction.ResultTableType))
				{
					hashSet.Add(createResultBlockAction.ResultTableType.Trim());
				}
			}
		}
		if (hashSet.Count <= 0)
		{
			existingRoutingLabelList.Items.Add(item);
			return false;
		}
		IEnumerable<ListItem> source = hashSet.Select((string label) => new ListItem(label, label));
		existingRoutingLabelList.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_SelectExistingLabels_Text), "0"));
		existingRoutingLabelList.Items.AddRange(source.ToArray());
		return true;
	}

	private void LoadItemsList()
	{
		for (int i = 1; i <= 10; i++)
		{
			itemsDropDownList.Items.Add(new ListItem(i.ToString(), i.ToString()));
		}
		itemsDropDownList.SelectedIndex = 1;
	}

	private void LoadResultSources()
	{
		FederationManager federationManager = null;
		federationManager = ((_PageLevel != SearchObjectLevel.Ssa) ? new FederationManager(_SearchApplication as SearchServiceApplicationProxy) : new FederationManager(_SearchApplication as SearchServiceApplication));
		resultSourceList.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_QuerysOriginalSource_Text), "0"));
		Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.PopulateResultSourceDropDownList(resultSourceList, federationManager, _PageOwner, _PageLevel ?? SearchObjectLevel.Ssa, idToUpperCase: true);
		if (resultSourceList.Items.Count > 0)
		{
			resultSourceList.SelectedIndex = 0;
		}
	}

	private static Dictionary<string, SPListItem> GetDisplayTemplates(string controlType, string templateLevel)
	{
		Dictionary<string, SPListItem> dictionary = new Dictionary<string, SPListItem>();
		SPListItemCollection applicableDisplayTemplates = DisplayTemplateDropDown.GetApplicableDisplayTemplates(controlType, templateLevel);
		if (applicableDisplayTemplates == null || applicableDisplayTemplates.Count == 0)
		{
			return dictionary;
		}
		foreach (SPListItem item in applicableDisplayTemplates)
		{
			if (!string.IsNullOrEmpty(item.Url))
			{
				string key = SPUtility.SiteRelativeUrlPrefix + item.Url;
				dictionary.Add(key, item);
			}
		}
		return dictionary;
	}

	private void LoadItemTemplatesData()
	{
		Dictionary<string, SPListItem> displayTemplates = GetDisplayTemplates("SearchResults", "Item");
		ListItem item = new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_UseResultTypes_Text), string.Empty);
		itemTemplateDropDownList.Items.Add(item);
		LoadTemplateData(displayTemplates, itemTemplateDropDownList);
		if (_PageLevel != SearchObjectLevel.SPSite)
		{
			SearchObjectLevel? searchObjectLevel = _PageLevel;
			if (searchObjectLevel.GetValueOrDefault() != SearchObjectLevel.SPWeb || !searchObjectLevel.HasValue)
			{
				itemTemplateDropDownList.Visible = false;
				itemTemplateUrl.Visible = true;
				itemTemplateLabel.Visible = false;
				itemTemplateUrlLabel.Visible = true;
				return;
			}
		}
		itemTemplateDropDownList.Visible = true;
		itemTemplateUrl.Visible = false;
		itemTemplateLabel.Visible = true;
		itemTemplateUrlLabel.Visible = false;
	}

	private void LoadGroupTemplatesData()
	{
		Dictionary<string, SPListItem> displayTemplates = GetDisplayTemplates("SearchResults", "Group");
		LoadTemplateData(displayTemplates, groupTemplateDropDownList);
		if (_PageLevel != SearchObjectLevel.SPSite)
		{
			SearchObjectLevel? searchObjectLevel = _PageLevel;
			if (searchObjectLevel.GetValueOrDefault() != SearchObjectLevel.SPWeb || !searchObjectLevel.HasValue)
			{
				groupTemplateDropDownList.Visible = false;
				groupTemplateUrl.Visible = true;
				groupTemplateLabel.Visible = false;
				groupTemplateUrlLabel.Visible = true;
				return;
			}
		}
		groupTemplateDropDownList.Visible = true;
		groupTemplateUrl.Visible = false;
		groupTemplateLabel.Visible = true;
		groupTemplateUrlLabel.Visible = false;
	}

	private void LoadTemplateData(Dictionary<string, SPListItem> itemTemplates, DropDownList templateDropDownList)
	{
		foreach (SPListItem value2 in itemTemplates.Values)
		{
			if (!string.IsNullOrEmpty(value2.Url))
			{
				string value = SPUtility.SiteRelativeUrlPrefix + value2.Url;
				ListItem item = new ListItem(value2.Title, value);
				templateDropDownList.Items.Add(item);
			}
		}
		itemsDropDownList.SelectedIndex = 0;
	}

	private static SearchServiceApplicationProxy GetSearchServiceApplicationProxy()
	{
		return (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
	}

	protected void btnOk_Click(object sender, EventArgs e)
	{
		try
		{
			EnsureInitialized();
			if (!base.IsValid)
			{
				return;
			}
			if (ResultBlockData == null)
			{
				ResultBlockData = new Microsoft.Office.Server.Search.Administration.ResultBlockData();
				ResultBlockData.Id = Guid.NewGuid();
				ResultBlockData.Title = new MultiLingualString<Microsoft.Office.Server.Search.Administration.ResultBlockData>(256, SSAInstallLanguageLCID, ResultBlockData);
			}
			int result = 0;
			if (int.TryParse(languagesDropDownList.SelectedValue, out result))
			{
				if (!string.IsNullOrEmpty(blockTitle.Text))
				{
					ResultBlockData.Title[result] = blockTitle.Text;
				}
				else
				{
					if (result == ResultBlockData.Title.DefaultLanguageLcid)
					{
						DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_QueryRuleResultBlockInvalidDefaultNotFound_Text));
						return;
					}
					if (ResultBlockData.Title.ContainsLCID(result))
					{
						ResultBlockData.Title.Remove(result);
					}
				}
			}
			if (ResultBlockData.QueryTransform == null)
			{
				ResultBlockData.QueryTransform = new QueryTransform(null);
			}
			ResultBlockData.QueryTransform.QueryTemplate = queryTemplate.Text;
			if (!Guid.TryParse(resultSourceList.SelectedValue, out var result2))
			{
				ResultBlockData.QueryTransform.SourceId = null;
			}
			else
			{
				ResultBlockData.QueryTransform.SourceId = result2;
			}
			if (ResultBlockData.QueryTransform.OverrideProperties == null)
			{
				ResultBlockData.QueryTransform.OverrideProperties = new QueryTransformProperties();
			}
			int result3 = 2;
			int.TryParse(itemsDropDownList.SelectedValue, out result3);
			ResultBlockData.QueryTransform.OverrideProperties["RowLimit"] = result3;
			ResultBlockData.QueryTransform.OverrideProperties["TotalRowsExactMinimum"] = result3;
			ReadQueryBuilderState();
			SearchObjectLevel? searchObjectLevel = _PageLevel;
			if ((searchObjectLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && searchObjectLevel.HasValue) || _PageLevel == SearchObjectLevel.SPSite)
			{
				ResultBlockData.GroupTemplateUrl = groupTemplateDropDownList.SelectedValue;
				ResultBlockData.ItemTemplateUrl = itemTemplateDropDownList.SelectedValue;
			}
			else
			{
				ResultBlockData.GroupTemplateUrl = (string.IsNullOrEmpty(groupTemplateUrl.Text) ? groupTemplateUrl.Text : groupTemplateUrl.Text.Trim());
				ResultBlockData.ItemTemplateUrl = (string.IsNullOrEmpty(itemTemplateUrl.Text) ? itemTemplateUrl.Text : itemTemplateUrl.Text.Trim());
			}
			CreateResultBlockAction.ThrowIfSameGroupAndItemTemplate(ResultBlockData.ItemTemplateUrl, ResultBlockData.GroupTemplateUrl);
			ResultBlockData.PromotedBlock = resultBlockAsBestBet.Checked;
			ResultBlockData.ShowMoreLink = moreLink.Checked;
			ResultBlockData.MoreLinkUrl = (ResultBlockData.ShowMoreLink ? moreLinkUrl.Text : string.Empty);
			if (newRoutingLabelRB.Checked)
			{
				ResultBlockData.ResultTableType = (string.IsNullOrWhiteSpace(newRoutingLabel.Text) ? null : newRoutingLabel.Text.Trim());
			}
			else if (existingRoutingLabelRB.Checked && existingRoutingLabelList.SelectedIndex > 0)
			{
				ResultBlockData.ResultTableType = (string.IsNullOrWhiteSpace(existingRoutingLabelList.SelectedValue) ? null : existingRoutingLabelList.SelectedValue.Trim());
			}
			string scriptLiteralToEncode = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeResultBlock(new Microsoft.Office.Server.Search.Administration.ResultBlockData[1] { ResultBlockData });
			string updatesControlId = ParmeterReader.UpdatesControlId;
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<script type='text/javascript'>");
			stringBuilder.Append("\r\n                    if(null!=window.frameElement) \r\n                    {\r\n                \t    var ret = new Array();\r\n                        ret['updatesControlId'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(updatesControlId) + "'\r\n        \t\t        ret['data'] = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'\r\n                        window.frameElement.commonModalDialogClose(1, ret);\r\n                    }");
			stringBuilder.Append("</script>");
			Context.Response.Write(stringBuilder);
			Context.Response.Flush();
			Context.Response.End();
		}
		catch (Exception ex)
		{
			DisplayError(ex.Message);
		}
	}

	protected void ValidateBlockTitle(object sender, ServerValidateEventArgs e)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		EnsureInitialized();
		try
		{
			if (ResultBlockData != null)
			{
				bool flag = false;
				foreach (KeyValuePair<int, string> item in (IEnumerable<KeyValuePair<int, string>>)ResultBlockData.Title)
				{
					if (item.Key == ResultBlockData.Title.DefaultLanguageLcid)
					{
						flag = true;
					}
				}
				if (!flag)
				{
					e.IsValid = false;
					blockTitleValidator.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultBlock_QueryRuleResultBlockInvalidDefaultNotFound_Text);
					return;
				}
			}
			if (languagesDropDownList.SelectedValue.Equals(SSAInstallLanguageLCID.ToString(), StringComparison.OrdinalIgnoreCase))
			{
				CreateResultBlockAction.ThrowIfInvalidResultTitle(e.Value, addParameterName: false);
			}
		}
		catch (ArgumentException ex)
		{
			e.IsValid = false;
			blockTitleValidator.ErrorMessage = ex.Message;
		}
	}

	protected void ValidateMoreLinkUrl(object sender, ServerValidateEventArgs e)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		try
		{
			if (moreLink.Checked)
			{
				Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(e.Value, string.Empty, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty, 2048);
				CreateResultBlockAction.ThrowIfInvalidResultTitleUrl(e.Value, addParameterName: false);
			}
		}
		catch (ArgumentException ex)
		{
			e.IsValid = false;
			moreLinkUrlValidator.ErrorMessage = ex.Message;
		}
	}

	protected void ValidateGroupTemplateUrl(object sender, ServerValidateEventArgs e)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		try
		{
			CreateResultBlockAction.ThrowIfInvalidGroupTemplate(e.Value, addParameterName: false);
		}
		catch (ArgumentException ex)
		{
			e.IsValid = false;
			groupTemplateUrlValidator.ErrorMessage = ex.Message;
		}
	}

	protected void ValidateItemTemplateUrl(object sender, ServerValidateEventArgs e)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		try
		{
			CreateResultBlockAction.ThrowIfInvalidItemTemplate(e.Value, addParameterName: false);
		}
		catch (ArgumentException ex)
		{
			e.IsValid = false;
			itemTemplateUrlValidator.ErrorMessage = ex.Message;
		}
	}

	private void ReadQueryBuilderState()
	{
		Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.ReadQueryBuilderState(QueryBuilderState, ResultBlockData.QueryTransform);
	}

	private void EnsureInitialized()
	{
		if (_IsInitialized)
		{
			return;
		}
		ParmeterReader = new Microsoft.Office.Server.Search.Internal.UI.ResultBlockPageParametersReader(Page.Request);
		string value = blockId.Value;
		if (!ParmeterReader.ResultBlockId.HasValue)
		{
			if (!Guid.TryParse(value, out var result))
			{
				ParmeterReader.ResultBlockId = null;
			}
			else
			{
				ParmeterReader.ResultBlockId = result;
			}
		}
		Microsoft.Office.Server.Search.Administration.ResultBlockData[] array = null;
		if (resultBlock != null && !string.IsNullOrEmpty(resultBlock.Value))
		{
			array = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeResultBlock(resultBlock.Value);
		}
		if (array != null && array.Count() > 0 && ParmeterReader.ResultBlockId.HasValue)
		{
			ResultBlockData = array.Where((Microsoft.Office.Server.Search.Administration.ResultBlockData rb) => rb.Id.Equals(ParmeterReader.ResultBlockId.Value)).FirstOrDefault();
		}
		if (builderReturnData != null && !string.IsNullOrEmpty(builderReturnData.Value))
		{
			QueryBuilderState = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeQueryBuilderState(builderReturnData.Value);
		}
		if (_PageLevel == SearchObjectLevel.Ssa)
		{
			SearchServiceApplicationInfo searchServiceApplicationInfo = _SearchApplication.GetSearchServiceApplicationInfo();
			SSAInstallLanguageLCID = searchServiceApplicationInfo.InstallLanguageLCID;
			SSAInstalledLanguages = searchServiceApplicationInfo.InstalledLanguages;
		}
		else
		{
			SearchServiceApplicationProxy = GetSearchServiceApplicationProxy();
			SearchServiceApplicationInfo cachedSearchServiceApplicationInfo = SearchServiceApplicationProxy.GetCachedSearchServiceApplicationInfo();
			SSAInstallLanguageLCID = cachedSearchServiceApplicationInfo.InstallLanguageLCID;
			SSAInstalledLanguages = cachedSearchServiceApplicationInfo.InstalledLanguages;
		}
		_IsInitialized = true;
	}
}
