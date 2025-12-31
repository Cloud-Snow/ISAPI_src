using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Renders the control that configures the key filters for a list view as an input field control for filtering the list view items.</summary>
[MdsCompliant(IsCompliant = true)]
public class KeyFiltersControl : TemplateBasedControl, IPostBackEventHandler
{
	private const string filterFormContainerID = "FilterFormContainer";

	private const string KeyFiltersContainerId = "idKeyFiltersContainer";

	private const string previousMDNContextListViewStateName = "KeyFiltersPreviousListId";

	private const string KeyFiltersApplyArg = "KeyFiltersApplyPostbackEvent";

	private const string KeyFiltersClearArg = "KeyFiltersClearPostbackEvent";

	internal Dictionary<string, DropDownList> lookupRangeOperatorControls = new Dictionary<string, DropDownList>();

	private SimpleItemForm currentFiltersForm;

	private bool m_childControlsCreated;

	private Control filterFormContainer;

	private bool clickedApplyFilters;

	private bool clickedClearFilters;

	private bool alreadyAppliedFilters;

	/// <summary>Gets or sets the value that indicates whether the <see cref="T:Microsoft.Office.Server.WebControls.KeyFiltersControl" /> control is visible.</summary>
	/// <returns>true if it is visible; otherwise, false.</returns>
	public override bool Visible
	{
		get
		{
			return base.Visible;
		}
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets the current filters form for the <see cref="T:Microsoft.Office.Server.WebControls.KeyFiltersControl" /> control.</summary>
	/// <returns>The 
	/// <see cref="T:Microsoft.Office.Server.WebControls.SimpleItemForm" /> object that represents the current filters form.</returns>
	public SimpleItemForm CurrentFiltersForm
	{
		get
		{
			if (currentFiltersForm == null)
			{
				currentFiltersForm = CreateKeyFiltersForm();
			}
			return currentFiltersForm;
		}
	}

	internal string FilterFormContainerElementId
	{
		get
		{
			if (filterFormContainer == null)
			{
				return string.Empty;
			}
			return "idKeyFiltersContainer";
		}
	}

	private Guid PreviousMDNContextListId
	{
		get
		{
			if (ViewState["KeyFiltersPreviousListId"] != null)
			{
				return (Guid)ViewState["KeyFiltersPreviousListId"];
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["KeyFiltersPreviousListId"] = value;
		}
	}

	/// <summary>Initializes an instance of a <see cref="T:Microsoft.Office.Server.WebControls.KeyFiltersControl" /> object.</summary>
	public KeyFiltersControl()
	{
		base.TemplateOverride = TemplateOverride.Template;
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Init" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnInit(EventArgs e)
	{
		MetadataNavigationContext.Current.KeyFiltersControl = this;
		base.OnInit(e);
	}

	/// <summary>Registers the JavaScript function to handle the key filter.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnPreRender(EventArgs e)
	{
		if (MetadataNavigationContext.Current.IsAssetPickerMode && Visible != MetadataNavigationContext.Current.ShowKeyFilters)
		{
			Visible = MetadataNavigationContext.Current.ShowKeyFilters;
		}
		if (Visible)
		{
			string key = "_mdnSubmitKeyFilters";
			if (!SPPageContentManager.IsStartupScriptRegistered(Page, typeof(KeyFiltersControl), key))
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("\r\nfunction _mdnSubmitKeyFilters(clearKeyFilters) {\r\n    var strUrl = GetUrlWithNoSortParameters('');\r\n    strUrl = RemovePagingArgs(strUrl);\r\n\r\n    var reSetPreQMark = /\\?/;\r\n    strUrl = strUrl.replace(reSetPreQMark , '?&');\r\n\r\n    if(clearKeyFilters)\r\n    {\r\n        var reFilterArgs = /&Filter[^&]*/gi;\r\n        strUrl = strUrl.replace(reFilterArgs, '');\r\n    }\r\n\r\n    var reIndexKey = /&IndexKey=[^&]*/gi;\r\n    strUrl = strUrl.replace(reIndexKey, '');\r\n\r\n    var reFallbackLimit = /&FallbackLimit=[^&]*/gi;\r\n    strUrl = strUrl.replace(reFallbackLimit, '');\r\n    \r\n    var reOverrideScopeKey = /&OverrideScope=[^&]*/gi;\r\n    strUrl = strUrl.replace(reOverrideScopeKey, '');\r\n\r\n    var reRestoreQMark = /\\?\\&/;\r\n    strUrl = strUrl.replace(reRestoreQMark, '?');\r\n\r\n    if (typeof(MSOWebPartPageFormName) != 'undefined')\r\n    {\r\n        var form = document.forms[MSOWebPartPageFormName];\r\n        if (null != form)\r\n        {\r\n            form.action = STSPageUrlValidation(strUrl);\r\n        }\r\n    }\r\n\r\n    if(clearKeyFilters)\r\n    {\r\n        ");
				stringBuilder.Append(Page.ClientScript.GetPostBackEventReference(this, "KeyFiltersClearPostbackEvent"));
				stringBuilder.Append(";\r\n    }\r\n    else\r\n    {\r\n        ");
				stringBuilder.Append(Page.ClientScript.GetPostBackEventReference(this, "KeyFiltersApplyPostbackEvent"));
				stringBuilder.Append(";\r\n    }\r\n}");
				SPPageContentManager.RegisterStartupScript(Page, typeof(KeyFiltersControl), key, stringBuilder.ToString());
			}
		}
		base.OnPreRender(e);
	}

	internal void RegisterRangeOperatorControl(string fieldInternalName, SPFieldType fieldType, DropDownList rangeOperatorDropDown)
	{
		if (rangeOperatorDropDown != null && !string.IsNullOrEmpty(fieldInternalName))
		{
			lookupRangeOperatorControls[fieldInternalName] = rangeOperatorDropDown;
			bool dateRangeOptions = SPFieldType.DateTime == fieldType;
			rangeOperatorDropDown.DataSource = GenerateDropDownRangeOperatorChoices(dateRangeOptions);
			rangeOperatorDropDown.DataTextField = "Text";
			rangeOperatorDropDown.DataValueField = "Value";
			rangeOperatorDropDown.DataBind();
		}
	}

	internal static DropDownList CurrentRangeOperatorDropDown(string fieldInternalName)
	{
		DropDownList result = null;
		if (!string.IsNullOrEmpty(fieldInternalName) && MetadataNavigationContext.Current != null && MetadataNavigationContext.Current.KeyFiltersControl != null && MetadataNavigationContext.Current.KeyFiltersControl.lookupRangeOperatorControls.ContainsKey(fieldInternalName))
		{
			result = MetadataNavigationContext.Current.KeyFiltersControl.lookupRangeOperatorControls[fieldInternalName];
		}
		return result;
	}

	internal static string CurrentRangeOperatorSelectedValue(string fieldInternalName)
	{
		string result = "Eq";
		DropDownList dropDownList = CurrentRangeOperatorDropDown(fieldInternalName);
		if (dropDownList != null && !string.IsNullOrEmpty(dropDownList.SelectedValue) && ("Geq" == dropDownList.SelectedValue || "Leq" == dropDownList.SelectedValue))
		{
			result = dropDownList.SelectedValue;
		}
		return result;
	}

	internal static void SetRangeOperatorSelectedValue(string fieldInternalName, string rangeOperatorValue)
	{
		string selectedValue = "Eq";
		if (!string.IsNullOrEmpty(rangeOperatorValue) && ("Geq" == rangeOperatorValue || "Leq" == rangeOperatorValue))
		{
			selectedValue = rangeOperatorValue;
		}
		DropDownList dropDownList = CurrentRangeOperatorDropDown(fieldInternalName);
		if (dropDownList != null)
		{
			dropDownList.SelectedValue = selectedValue;
		}
	}

	private static ListItemCollection GenerateDropDownRangeOperatorChoices(bool dateRangeOptions)
	{
		ListItemCollection listItemCollection = new ListItemCollection();
		ListItem listItem = new ListItem();
		ListItem listItem2 = new ListItem();
		ListItem listItem3 = new ListItem();
		if (dateRangeOptions)
		{
			listItem.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_DateEq, CultureInfo.CurrentUICulture);
			listItem2.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_DateLeq, CultureInfo.CurrentUICulture);
			listItem3.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_DateGeq, CultureInfo.CurrentUICulture);
		}
		else
		{
			listItem.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_NumberEq, CultureInfo.CurrentUICulture);
			listItem2.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_NumberLeq, CultureInfo.CurrentUICulture);
			listItem3.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilterRangeOperation_NumberGeq, CultureInfo.CurrentUICulture);
		}
		listItem.Value = "Eq";
		listItemCollection.Add(listItem);
		listItem2.Value = "Leq";
		listItemCollection.Add(listItem2);
		listItem3.Value = "Geq";
		listItemCollection.Add(listItem3);
		return listItemCollection;
	}

	internal void ApplyOrClearKeyFilterConditionsToContext()
	{
		if (MetadataNavigationContext.Current.XsltListViewWebPart != null && CurrentFiltersForm != null)
		{
			alreadyAppliedFilters = true;
			Dictionary<string, FilterOperation> filterOperations = MetadataNavigationContext.Current.XsltListViewWebPart.FilterOperations;
			if (clickedClearFilters)
			{
				ULS.SendTraceTag(2004448378u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "KeyFiltersControl: Clicked on ClearFilters so clearing all filters from the XsltListViewWebPart and emptying filter form values.");
				filterOperations.Clear();
			}
			if (clickedApplyFilters || MetadataNavigationContext.TreeNodeWasClicked)
			{
				ApplyFiltersFromFieldControlsValues();
			}
		}
	}

	private void ApplyFiltersFromFieldControlsValues()
	{
		SPFormContext formContext = CurrentFiltersForm.ItemContext.FormContext;
		Dictionary<string, FilterOperation> filterOperations = MetadataNavigationContext.Current.XsltListViewWebPart.FilterOperations;
		FilterOperation filterOperation = null;
		if (filterOperations.ContainsKey("ID"))
		{
			filterOperation = filterOperations["ID"];
		}
		if (clickedApplyFilters && filterOperation != null && filterOperation.OperationType == "Geq" && MetadataNavigationContext.Current != null && MetadataNavigationContext.Current.FallbackLimitId <= 0)
		{
			QueryClause queryClause = new QueryClause("ID", "Counter", "Geq", (-1).ToString(CultureInfo.InvariantCulture));
			ULS.SendTraceTag(1731688807u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Applying key filters: Removing stale lower limit ID Geq filter: [ID > {0}] replace with override [{1}]", filterOperation.FilterValue.ToString(CultureInfo.InvariantCulture), queryClause.ToString());
			MetadataNavigationContext.Current.AddOverrideClause(queryClause);
			MetadataNavigationContext.Current.XsltListViewWebPart.AddServerFilterOperationHash = true;
		}
		filterOperations.Clear();
		ULS.SendTraceTag(2004448610u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "FeatureUsageEvent: KeyFiltersControl: Clicked on ApplyFilters, so setting key filter values for XsltListViewWebPart during DataBinding [{0}]", CurrentFiltersForm.ItemContext.Fields.SchemaXml);
		foreach (BaseFieldControl item in formContext.FieldControlCollection)
		{
			DateTimeField dateTimeField = item as DateTimeField;
			if (item is NumberField || item is CurrencyField || null != dateTimeField)
			{
				if (dateTimeField != null)
				{
					dateTimeField.Validate(validateMemberControl: true);
				}
				else
				{
					item.Validate();
				}
			}
			QueryClause fieldControlValueQueryClause = GetFieldControlValueQueryClause(item);
			if (fieldControlValueQueryClause != null && !MatchesCurrentTreeField(item.FieldName))
			{
				if (MetadataNavigationContext.Current.IsListRootFolder)
				{
					MetadataNavigationContext.Current.ForceViewScope = SPViewScope.RecursiveAll;
				}
				ULS.SendTraceTag(2004448873u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "KeyFiltersControl[{0}]: Add overriding query clause in context [{1}]{2}", item.FieldName, fieldControlValueQueryClause.ToString(), fieldControlValueQueryClause.ClauseXml);
				MetadataNavigationContext.Current.AddOverrideClause(fieldControlValueQueryClause);
				MetadataNavigationContext.Current.XsltListViewWebPart.AddServerFilterOperationHash = true;
			}
		}
	}

	internal static QueryClause GetFieldControlValueQueryClause(BaseFieldControl eachFieldControl)
	{
		if (eachFieldControl == null)
		{
			return null;
		}
		SPFieldType sPFieldType = eachFieldControl.Field.Type;
		object value = eachFieldControl.Value;
		Guid termGuid = Guid.Empty;
		bool termIncludeDescendents = false;
		string text = ((value == null) ? string.Empty : value.ToString());
		if (eachFieldControl is UserField && value != null)
		{
			sPFieldType = SPFieldType.Lookup;
			text = GetUserFieldValueFilterString(value);
		}
		if (eachFieldControl is DateTimeField && value != null)
		{
			text = GetDateFieldValueFilterString(value);
		}
		if (eachFieldControl is TaxonomyFieldControl && value != null)
		{
			sPFieldType = SPFieldType.Lookup;
			text = GetTaxFieldValueFilterString(value, eachFieldControl.Field as TaxonomyField, out termGuid, out termIncludeDescendents);
		}
		if (eachFieldControl is DropDownChoiceField dropDownChoiceField && value != null)
		{
			SPField sPField = MetadataNavigationContext.Current.List.Fields[dropDownChoiceField.Field.Id];
			if (sPField.Type == SPFieldType.Boolean)
			{
				sPFieldType = SPFieldType.Boolean;
				text = GetBooleanFieldValueFilterString(value);
			}
			else if (sPField.Type == SPFieldType.ContentTypeId)
			{
				sPFieldType = SPFieldType.ContentTypeId;
				text = GetCtFieldValueFilterString(MetadataNavigationContext.Current.List, value);
			}
		}
		QueryClause queryClause = null;
		if (!string.IsNullOrEmpty(text))
		{
			if (SPFieldType.Lookup != sPFieldType)
			{
				queryClause = ((!SimpleItemForm.IsFieldTypeRangeCapable(sPFieldType)) ? CreateBasicEqualityClause(eachFieldControl, text) : CreateRangeClause(eachFieldControl, text));
			}
			else
			{
				queryClause = CreateLookupInClause(eachFieldControl, text);
				if (Guid.Empty != termGuid)
				{
					queryClause.TermId = termGuid;
					queryClause.TermIncludeDescendents = termIncludeDescendents;
				}
			}
			queryClause.CorrectClauseXmlValueType(sPFieldType);
		}
		return queryClause;
	}

	private static QueryClause CreateBasicEqualityClause(BaseFieldControl eachFieldControl, string eachFilterValueString)
	{
		return new QueryClause(eachFieldControl.Field.InternalName, SPFieldType.Text.ToString(), "Eq", eachFilterValueString);
	}

	private static QueryClause CreateRangeClause(BaseFieldControl eachFieldControl, string eachFilterValueString)
	{
		string clauseOperator = CurrentRangeOperatorSelectedValue(eachFieldControl.Field.InternalName);
		return new QueryClause(clauseFieldCamlType: (SPFieldType.DateTime != eachFieldControl.Field.Type) ? SPFieldType.Text.ToString() : SPFieldType.DateTime.ToString(), clauseFieldName: eachFieldControl.Field.InternalName, clauseOperator: clauseOperator, clauseValue: eachFilterValueString);
	}

	private static QueryClause CreateLookupInClause(BaseFieldControl eachFieldControl, string eachFilterValueString)
	{
		bool flag = false;
		if (eachFieldControl.Field is TaxonomyField { IsKeyword: not false })
		{
			flag = true;
		}
		return new QueryClause(flag ? "TaxCatchAll" : eachFieldControl.Field.InternalName, SPFieldType.Text.ToString(), "In", eachFilterValueString, clauseIsLookupId: true);
	}

	private static string GetBooleanFieldValueFilterString(object filterValue)
	{
		string value = filterValue as string;
		if (string.IsNullOrEmpty(value))
		{
			return string.Empty;
		}
		string text = SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldYes", null);
		if (!text.Equals(value, StringComparison.OrdinalIgnoreCase))
		{
			return "0";
		}
		return "1";
	}

	private static string GetBooleanFieldValueFromFilterString(string filterString)
	{
		if (string.IsNullOrEmpty(filterString))
		{
			return string.Empty;
		}
		if (!"1".Equals(filterString, StringComparison.Ordinal))
		{
			return SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldNo", null);
		}
		return SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldYes", null);
	}

	private static string GetCtFieldValueFilterString(SPList parentList, object filterValue)
	{
		string text = filterValue as string;
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		SPContentType sPContentType = parentList.ContentTypes[text];
		return sPContentType.Id.ToString();
	}

	private static string GetCtFieldValueFromFilterString(SPList parentList, string filterString)
	{
		if (string.IsNullOrEmpty(filterString))
		{
			return string.Empty;
		}
		SPContentTypeId id = new SPContentTypeId(filterString);
		return parentList.ContentTypes[id].Name;
	}

	private static string GetTaxFieldValueFilterString(object filterValue, TaxonomyField taxonomyField, out Guid termGuid, out bool termIncludeDescendents)
	{
		termIncludeDescendents = false;
		termGuid = Guid.Empty;
		TaxonomyFieldValue taxonomyFieldValue = filterValue as TaxonomyFieldValue;
		ICollection<TaxonomyFieldValue> collection = filterValue as ICollection<TaxonomyFieldValue>;
		if (collection == null && taxonomyFieldValue != null && !string.IsNullOrEmpty(taxonomyFieldValue.TermGuid))
		{
			collection = new List<TaxonomyFieldValue>(1);
			collection.Add(taxonomyFieldValue);
		}
		if (taxonomyField == null || collection == null || collection.Count == 0)
		{
			return string.Empty;
		}
		Guid termSetId = (taxonomyField.IsKeyword ? Guid.Empty : taxonomyField.TermSetId);
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		foreach (TaxonomyFieldValue item in collection)
		{
			try
			{
				termGuid = new Guid(item.TermGuid);
			}
			catch (FormatException)
			{
				continue;
			}
			int[] wssIdsOfTerm = TaxonomyField.GetWssIdsOfTerm(SPContext.Current.Site, taxonomyField.SspId, termSetId, termGuid, includeDescendants: false, 500);
			List<int> list = new List<int>(wssIdsOfTerm);
			if (taxonomyField.IsKeyword)
			{
				AppendIdsForKeywordTermsInOtherTermsets(termGuid, taxonomyField, list);
			}
			foreach (int item2 in list)
			{
				if (!flag)
				{
					stringBuilder.Append(",");
				}
				stringBuilder.Append(item2);
				flag = false;
			}
		}
		string text = stringBuilder.ToString();
		if (string.IsNullOrEmpty(text))
		{
			return 0.ToString(CultureInfo.InvariantCulture);
		}
		return text;
	}

	private static void AppendIdsForKeywordTermsInOtherTermsets(Guid termGuid, TaxonomyField taxonomyField, List<int> wssItemIdList)
	{
		TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
		Term term = taxonomySession.GetTerm(termGuid);
		if (term == null)
		{
			return;
		}
		foreach (TermSet termSet in term.TermSets)
		{
			if (termSet.Id != Guid.Empty)
			{
				int[] wssIdsOfTerm = TaxonomyField.GetWssIdsOfTerm(SPContext.Current.Site, taxonomyField.SspId, termSet.Id, termGuid, includeDescendants: false, 500);
				wssItemIdList.AddRange(wssIdsOfTerm);
			}
		}
	}

	private static string GetDateFieldValueFilterString(object filterValue)
	{
		if (filterValue == null || !(filterValue is DateTime dateTime))
		{
			return string.Empty;
		}
		return dateTime.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
	}

	private static string GetUserFieldValueFilterString(object filterValue)
	{
		int result = -1;
		string text = filterValue as string;
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		int.TryParse(text, out result);
		return result.ToString(CultureInfo.InvariantCulture);
	}

	internal static bool MatchesCurrentTreeField(string fieldInternalName)
	{
		if (HttpContext.Current == null)
		{
			return false;
		}
		string strA = HttpContext.Current.Request.QueryString["TreeField"];
		return 0 == string.Compare(strA, fieldInternalName, StringComparison.OrdinalIgnoreCase);
	}

	internal void MatchKeyFiltersFormToContextFilterValues()
	{
		if (MetadataNavigationContext.Current.XsltListViewWebPart == null)
		{
			return;
		}
		ULS.SendTraceTag(2004448874u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "KeyFiltersControl: Matching filter values for XsltListViewWebPart back into key filters form after OnPreRender");
		Dictionary<string, FilterOperation> filterOperations = MetadataNavigationContext.Current.XsltListViewWebPart.FilterOperations;
		if (CurrentFiltersForm == null || CurrentFiltersForm.ItemContext == null || CurrentFiltersForm.ItemContext.FormContext == null)
		{
			Visible = false;
			return;
		}
		SPContext itemContext = CurrentFiltersForm.ItemContext;
		if (itemContext.FormContext.FieldControlCollection.Count == 0)
		{
			Visible = false;
			return;
		}
		Visible = true;
		CurrentFiltersForm.Visible = true;
		foreach (BaseFieldControl item in itemContext.FormContext.FieldControlCollection)
		{
			SPField sPField = itemContext.Fields[item.Field.Id];
			string text = item.FieldName;
			if (sPField is TaxonomyField { IsKeyword: not false })
			{
				text = "TaxCatchAll";
			}
			if (!filterOperations.ContainsKey(text))
			{
				continue;
			}
			FilterOperation filterOperation = filterOperations[text];
			string text2 = ((filterOperation.FilterValue == null) ? string.Empty : filterOperation.FilterValue);
			ULS.SendTraceTag(2004448875u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "KeyFiltersControl: Setting XsltListViewWebPart filter value into key filters form: [{0}]=[{1}]", text, text2);
			if (string.IsNullOrEmpty(text2))
			{
				continue;
			}
			object fieldKeyFilterValueFromWebPartFilter = GetFieldKeyFilterValueFromWebPartFilter(text2, sPField, itemContext.List);
			if (fieldKeyFilterValueFromWebPartFilter == null)
			{
				continue;
			}
			try
			{
				item.Value = fieldKeyFilterValueFromWebPartFilter;
				SetRangeOperatorSelectedValue(item.FieldName, filterOperation.OperationType);
				if (!(item.Value is TaxonomyFieldValueCollection taxonomyFieldValueCollection))
				{
					continue;
				}
				TaxonomyFieldValueCollection taxonomyFieldValueCollection2 = new TaxonomyFieldValueCollection(SPContext.Current.List.Fields[sPField.Id]);
				Dictionary<string, TaxonomyFieldValue> dictionary = new Dictionary<string, TaxonomyFieldValue>();
				bool flag = false;
				foreach (TaxonomyFieldValue item2 in taxonomyFieldValueCollection)
				{
					if (dictionary.ContainsKey(item2.TermGuid))
					{
						flag = true;
						continue;
					}
					taxonomyFieldValueCollection2.Add(item2);
					dictionary.Add(item2.TermGuid, item2);
				}
				if (flag)
				{
					item.Value = taxonomyFieldValueCollection2;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2004448880u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "KeyFiltersControl: Failed to set key fitler value from web part [{0}]=[{1}] - {2}", text, (fieldKeyFilterValueFromWebPartFilter == null) ? "{Null value}" : fieldKeyFilterValueFromWebPartFilter.ToString(), ex.ToString());
				if (text2 == null)
				{
					throw;
				}
			}
		}
	}

	private static object GetFieldKeyFilterValueFromWebPartFilter(string filterValueString, SPField eachSPField, SPList list)
	{
		object obj = null;
		SPFieldType type = eachSPField.Type;
		switch (type)
		{
		case SPFieldType.Choice:
		{
			obj = filterValueString;
			SPField sPField = list.Fields[eachSPField.Id];
			if (sPField.Type == SPFieldType.Boolean)
			{
				obj = GetBooleanFieldValueFromFilterString(filterValueString);
			}
			else if (sPField.Type == SPFieldType.ContentTypeId)
			{
				obj = GetCtFieldValueFromFilterString(list, filterValueString);
			}
			break;
		}
		case SPFieldType.DateTime:
		{
			if (DateTime.TryParse(filterValueString, out var result2))
			{
				obj = result2;
				break;
			}
			obj = null;
			ULS.SendTraceTag(1717974373u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "KeyFiltersControl: Failed parse DateTime from web part filter operation [{0}] - Filter value: {1}", eachSPField.InternalName, filterValueString);
			break;
		}
		case SPFieldType.Integer:
		case SPFieldType.Number:
		case SPFieldType.Currency:
		case SPFieldType.User:
		{
			double result = 0.0;
			if (double.TryParse(filterValueString, NumberStyles.Any, CultureInfo.InvariantCulture, out result))
			{
				obj = result;
				if (type == SPFieldType.User)
				{
					obj = filterValueString;
				}
			}
			else
			{
				obj = null;
				ULS.SendTraceTag(1717974374u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "KeyFiltersControl: Failed parse number from web part filter operation [{0}] - Filter value: {1}", eachSPField.InternalName, filterValueString);
			}
			break;
		}
		case SPFieldType.Invalid:
			filterValueString = filterValueString.Replace(",", SPFieldMultiColumnValue.Delimiter + " " + SPFieldMultiColumnValue.Delimiter);
			filterValueString = filterValueString + SPFieldMultiColumnValue.Delimiter + " ";
			obj = new TaxonomyFieldValueCollection(filterValueString, SPContext.Current.List.Fields[eachSPField.Id]);
			break;
		default:
			obj = null;
			break;
		}
		return obj;
	}

	internal void ResetCurrentFiltersForm()
	{
		if (currentFiltersForm != null)
		{
			currentFiltersForm.Visible = false;
			currentFiltersForm.ID = "ClearedKeyFiltersForm";
			currentFiltersForm.ItemContext.FormContext.FieldControlCollection.Clear();
			filterFormContainer.Controls.Remove(currentFiltersForm);
		}
		currentFiltersForm = CreateKeyFiltersForm();
		if (currentFiltersForm != null)
		{
			bool visible = (currentFiltersForm.Visible = true);
			Visible = visible;
		}
		if (filterFormContainer != null)
		{
			filterFormContainer.Controls.Add(CurrentFiltersForm);
		}
	}

	/// <summary>Creates the child controls</summary>
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (m_childControlsCreated || MetadataNavigationContext.Current.IsConfigPageMode)
		{
			return;
		}
		if (!MetadataNavigationContext.Current.UseCurrentPageUrl)
		{
			bool flag = Guid.Empty != MetadataNavigationContext.Current.ListId;
			bool flag2 = SPContext.Current.ItemId > 0;
			if (!flag || (flag && flag2) || !MetadataNavigationContext.Current.ShowKeyFilters)
			{
				return;
			}
		}
		Visible = true;
		base.CreateChildControls();
		filterFormContainer = TemplateContainer.FindControl("FilterFormContainer");
		if (filterFormContainer == null)
		{
			string message = string.Format(CultureInfo.CurrentUICulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilters_NoFilterFormContainerInTemplate, CultureInfo.CurrentUICulture), new object[2] { base.TemplateName, "FilterFormContainer" });
			throw new ArgumentException(message);
		}
		if (MetadataNavigationContext.Current.ShowKeyFilters)
		{
			if (PreviousMDNContextListId == Guid.Empty)
			{
				PreviousMDNContextListId = MetadataNavigationContext.Current.ListId;
			}
			if (CurrentFiltersForm == null)
			{
				filterFormContainer.Controls.Add(new LiteralControl(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFilters_NoConfiguredFilters, CultureInfo.CurrentUICulture)));
				Visible = false;
			}
			else
			{
				CurrentFiltersForm.AlternateTemplate = base.AlternateTemplate;
				if (PreviousMDNContextListId != MetadataNavigationContext.Current.ListId)
				{
					filterFormContainer.EnableViewState = false;
				}
				filterFormContainer.Controls.Add(CurrentFiltersForm);
			}
		}
		else
		{
			Visible = false;
		}
		PreviousMDNContextListId = MetadataNavigationContext.Current.ListId;
		m_childControlsCreated = true;
	}

	/// <summary>Handles the post back event for the <see cref="T:Microsoft.Office.Server.WebControls.KeyFiltersControl" /> control when it posts back to the server.</summary>
	/// <param name="eventArgument">The <see cref="T:System.String" /> object that contains the event data.</param>
	public void RaisePostBackEvent(string eventArgument)
	{
		switch (eventArgument)
		{
		case "KeyFiltersApplyPostbackEvent":
			clickedApplyFilters = true;
			EnsureReapplyAndForceDataBind();
			break;
		case "KeyFiltersClearPostbackEvent":
			clickedClearFilters = true;
			ResetCurrentFiltersForm();
			EnsureReapplyAndForceDataBind();
			break;
		}
	}

	private void EnsureReapplyAndForceDataBind()
	{
		if (alreadyAppliedFilters)
		{
			ApplyOrClearKeyFilterConditionsToContext();
			MetadataNavigationContext.Current.ForceDataBind(rebuildCache: true);
		}
	}

	private SimpleItemForm CreateKeyFiltersForm()
	{
		MetadataNavigationSettings current = MetadataNavigationSettings.Current;
		SimpleItemForm simpleItemForm = null;
		if (current != null && current.IsEnabled && MetadataNavigationContext.Current.List != null)
		{
			SPFieldCollection fields = MetadataNavigationContext.Current.List.Fields;
			simpleItemForm = new SimpleItemForm(MetadataNavigationContext.Current.Web);
			simpleItemForm.ControlMode = SPControlMode.Edit;
			simpleItemForm.AlternateTemplate = base.AlternateTemplate;
			List<SPField> list = new List<SPField>();
			foreach (MetadataNavigationKeyFilter configuredKeyFilter in current.ConfiguredKeyFilters)
			{
				SPField sPField = configuredKeyFilter.TryGetFieldObject(fields);
				if (sPField != null)
				{
					list.Add(sPField);
				}
			}
			simpleItemForm.CreateSimpleItemFieldsSchema(list);
		}
		return simpleItemForm;
	}
}
