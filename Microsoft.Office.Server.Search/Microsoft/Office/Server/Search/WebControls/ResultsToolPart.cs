using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

public abstract class ResultsToolPart : DisplayToolPart
{
	protected ResultScriptWebPart resultScriptWebPart;

	protected QueryGroupDropDown _QueryGroupDropDown;

	protected TextBox _NumOfItemsTextBox;

	protected Label _QueryBuilderMessage;

	protected Button _LaunchQueryBuilder;

	protected HtmlGenericControl querySection;

	protected HtmlGenericControl settingsSection;

	private static bool IsSmallBusinessWebsite => SPContext.Current.SiteFeatures[Microsoft.SharePoint.Publishing.FeatureIds.SmallBusinessWebsite] != null;

	internal string FormFieldNameForQuery => "QueryDataHField_" + ClientID;

	public ResultsToolPart()
	{
		Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CoreResultsToolPart_Title);
	}

	public override void ApplyChanges()
	{
		EnsureChildControls();
		base.ApplyChanges();
		try
		{
			SaveBasicProperties();
			if (!resultScriptWebPart.UseSharedDataProvider)
			{
				SaveQueryBuilderData();
			}
		}
		catch (ArgumentException ex)
		{
			base.ErrorText = ex.Message;
		}
	}

	protected override void RenderToolPart(HtmlTextWriter output)
	{
		PopulateBasicProperties();
		base.RenderToolPart(output);
	}

	protected override void CreateChildControls()
	{
		resultScriptWebPart = (ResultScriptWebPart)base.ParentToolPane.SelectedWebPart;
		CreateSections();
		PopulateBasicProperties();
		base.CreateChildControls();
	}

	protected virtual void CreateSections()
	{
		_QueryGroupDropDown = new QueryGroupDropDown();
		_QueryGroupDropDown.ID = ToolPartQualifier + "QueryGroupDropDown";
		Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryGroup), null, _QueryGroupDropDown));
		CreateQuerySectionControls();
		CreateSettingsSectionControls();
	}

	protected virtual void CreateQuerySectionControls()
	{
		if (querySection != null)
		{
			return;
		}
		querySection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_ExpandCategory_Query), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_CollapseCategory_Query), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_Category_Query), "configureQuery", "WSSEndUser_CBSSearchCriteria", removeUserSectionTitleBorder: true);
		CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(querySection, "configureQuery", expandByDefault: true);
		_QueryBuilderMessage = new Label();
		_QueryBuilderMessage.Visible = !IsSmallBusinessWebsite;
		querySection.Controls.Add(_QueryBuilderMessage);
		_LaunchQueryBuilder = new Button();
		querySection.Controls.Add(_LaunchQueryBuilder);
		_NumOfItemsTextBox = new TextBox();
		_NumOfItemsTextBox.ID = ToolPartQualifier + "NumOfItemsTextBox";
		_NumOfItemsTextBox.Text = "3";
		_NumOfItemsTextBox.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.Results_NumberOfItems_Tooltip);
		querySection.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.Results_NumberOfItems), null, _NumOfItemsTextBox));
		string hiddenFieldInitialValue = string.Empty;
		if (Page != null && Page.Request != null && Page.Request.Form != null && !string.IsNullOrEmpty(Page.Request.Form[FormFieldNameForQuery]) && Page.Request.Params.Get("__EVENTTARGET") != "aspnetForm")
		{
			hiddenFieldInitialValue = Page.Request.Form[FormFieldNameForQuery];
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
			queryBuilderState.RankRules = resultScriptWebPart.DataProvider.RankRules;
			queryBuilderState.TrimDuplicates = resultScriptWebPart.DataProvider.TrimDuplicates;
			queryBuilderState.TimeZoneId = resultScriptWebPart.DataProvider.TimeZoneId;
			if (resultScriptWebPart.DataProvider.FallbackRefinementFilters != null)
			{
				queryBuilderState.Filters = resultScriptWebPart.DataProvider.FallbackRefinementFilters.ToArray();
			}
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			hiddenFieldInitialValue = javaScriptSerializer.Serialize(queryBuilderState);
		}
		SPPageContentManager.RegisterHiddenField(Page, FormFieldNameForQuery, hiddenFieldInitialValue);
	}

	protected virtual void CreateSettingsSectionControls()
	{
		if (settingsSection == null)
		{
			settingsSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_ExpandCategory_Settings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_CollapseCategory_Settings), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CBS_Category_Settings), "configureSettings", null, removeUserSectionTitleBorder: true);
			CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(settingsSection, "configureSettings", expandByDefault: false);
			_QueryGroupDropDown = new QueryGroupDropDown();
			_QueryGroupDropDown.ID = ToolPartQualifier + "QueryGroupDropDown";
			settingsSection.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryGroup), null, _QueryGroupDropDown));
		}
	}

	private void PopulateBasicProperties()
	{
		if (!_QueryGroupDropDown.FillPageQueryGroups(resultScriptWebPart.QueryGroupName, SPHttpUtility.HtmlDecode(resultScriptWebPart.EffectiveTitle), resultScriptWebPart.DataProvider, isAddSelf: true))
		{
			_QueryBuilderMessage.Text = SPHttpUtility.NoEncode("<span class=\"ms-ToolPaneError ms-ToolPaneBorder\">" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryBuilderLabel_InvalidQueryTarget) + "</span>");
			_QueryBuilderMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryBuilderLabel_InvalidQueryTarget);
		}
		else if (resultScriptWebPart.UseSharedDataProvider)
		{
			DataProviderScriptWebPart dataProvider = base.AppManager.QueryGroups[resultScriptWebPart.QueryGroupName].DataProvider;
			string text = string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryBuilderLabel_UsingOtherQuery), new object[2]
			{
				"RelevantResults",
				SPHttpUtility.HtmlEncode(dataProvider.Title)
			});
			_QueryBuilderMessage.Text = text;
			_QueryBuilderMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryBuilderLabel_UsingOtherQuery_Tooltip);
		}
		_NumOfItemsTextBox.Text = resultScriptWebPart.ResultsPerPage.ToString();
		_LaunchQueryBuilder.Visible = !IsSmallBusinessWebsite;
		_LaunchQueryBuilder.Style.Add(HtmlTextWriterStyle.MarginLeft, "0px");
		string str = string.Empty;
		if (HttpContext.Current != null)
		{
			str = HttpContext.Current.Request.RawUrl;
		}
		_LaunchQueryBuilder.Text = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ToolPart_QueryBuilder);
		_LaunchQueryBuilder.Style.Add(HtmlTextWriterStyle.MarginLeft, "0px");
		string text2 = string.Empty;
		string text3 = string.Empty;
		string text4 = string.Empty;
		TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
		if (current != null)
		{
			NavigationTerm friendlyUrlTerm = current.FriendlyUrlTerm;
			if (friendlyUrlTerm != null)
			{
				text2 = friendlyUrlTerm.Id.ToString();
				text3 = friendlyUrlTerm.TermSet.Id.ToString();
				text4 = friendlyUrlTerm.TermSet.TermStoreId.ToString();
			}
		}
		string text5 = null;
		text5 = ((!(resultScriptWebPart is ContentBySearchWebPart)) ? QueryBuilderMode.ResultScriptWebPart.ToString() : (resultScriptWebPart.UseSimplifiedQueryBuilder ? QueryBuilderMode.PredefinedCBS.ToString() : QueryBuilderMode.Full.ToString()));
		_LaunchQueryBuilder.OnClientClick = "Search.Configuration.QueryBuilder.launchQueryBuilder('" + HttpUtility.UrlEncode(str) + "','" + SPContext.Current.ListId.ToString("B") + "','" + SPContext.Current.ItemId + "'," + resultScriptWebPart.ResultsPerPage + ",'" + text2 + "','" + text3 + "','" + text4 + "','" + text5 + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(FormFieldNameForQuery) + "');return false;";
		_LaunchQueryBuilder.Enabled = !resultScriptWebPart.UseSharedDataProvider;
	}

	private void SaveBasicProperties()
	{
		string text = string.Empty;
		if (resultScriptWebPart.DataProvider != null)
		{
			text = resultScriptWebPart.DataProvider.QueryGroupName;
		}
		if (string.IsNullOrEmpty(_QueryGroupDropDown.SelectedValue))
		{
			ShowError(_QueryGroupDropDown, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.DisplayScriptWebPart_QueryBuilderLabel_InvalidQueryTarget));
		}
		else
		{
			resultScriptWebPart.QueryGroupName = _QueryGroupDropDown.SelectedValue;
		}
		if (resultScriptWebPart.QueryGroupName.Equals(Guid.Empty.ToString(), StringComparison.OrdinalIgnoreCase) || text == resultScriptWebPart.QueryGroupName)
		{
			resultScriptWebPart.UseSharedDataProvider = false;
			if (_QueryGroupDropDown.SelectedValue.Equals(Guid.Empty.ToString(), StringComparison.OrdinalIgnoreCase))
			{
				if (resultScriptWebPart.DataProvider != null)
				{
					resultScriptWebPart.QueryGroupName = text;
				}
				else
				{
					resultScriptWebPart.QueryGroupName = Guid.NewGuid().ToString();
				}
			}
		}
		else
		{
			if (!resultScriptWebPart.UseSharedDataProvider)
			{
				ListItem listItem = _QueryGroupDropDown.Items.FindByValue(text);
				if (listItem != null)
				{
					listItem.Value = Guid.Empty.ToString();
				}
			}
			resultScriptWebPart.UseSharedDataProvider = true;
			if (base.AppManager.QueryGroups.ContainsKey(text))
			{
				base.AppManager.QueryGroups.Remove(text);
			}
		}
		if (int.TryParse(_NumOfItemsTextBox.Text, out var result))
		{
			resultScriptWebPart.ResultsPerPage = result;
		}
		else
		{
			ShowError(_NumOfItemsTextBox, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ToolPart_Error_ValueNotInteger));
		}
	}

	private void SaveQueryBuilderData()
	{
		if (Page.Request != null && Page.Request.Form != null && !string.IsNullOrEmpty(Page.Request.Form[FormFieldNameForQuery]) && resultScriptWebPart.DataProvider != null)
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			Microsoft.Office.Server.Search.WebControls.QueryBuilderState queryBuilderState = javaScriptSerializer.Deserialize<Microsoft.Office.Server.Search.WebControls.QueryBuilderState>(Page.Request.Form[FormFieldNameForQuery]);
			resultScriptWebPart.DataProvider.QueryTemplate = queryBuilderState.QueryTemplate;
			resultScriptWebPart.DataProvider.AsynchronousResultRetrieval = queryBuilderState.Async;
			if (Guid.TryParse(queryBuilderState.SourceId, out var result))
			{
				resultScriptWebPart.DataProvider.SourceID = result.ToString();
				resultScriptWebPart.DataProvider.SourceName = queryBuilderState.SourceName;
				resultScriptWebPart.DataProvider.SourceLevel = queryBuilderState.SourceLevel;
			}
			resultScriptWebPart.DataProvider.CollapseSpecification = queryBuilderState.CollapseSpecification;
			resultScriptWebPart.DataProvider.FallbackRankingModelID = queryBuilderState.RankModelId;
			resultScriptWebPart.DataProvider.FallbackSort = queryBuilderState.Sorts;
			resultScriptWebPart.DataProvider.Properties = queryBuilderState.Properties;
			resultScriptWebPart.DataProvider.ClientType = queryBuilderState.ClientType;
			resultScriptWebPart.DataProvider.EnableQueryRules = queryBuilderState.EnableQueryRules;
			resultScriptWebPart.DataProvider.RankRules = queryBuilderState.RankRules;
			resultScriptWebPart.DataProvider.TrimDuplicates = queryBuilderState.TrimDuplicates;
			if (queryBuilderState.Filters != null)
			{
				resultScriptWebPart.DataProvider.FallbackRefinementFilters = new List<RefinementCategory>(queryBuilderState.Filters);
			}
			else
			{
				resultScriptWebPart.DataProvider.FallbackRefinementFilters = null;
			}
		}
	}
}
