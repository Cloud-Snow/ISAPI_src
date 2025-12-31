using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditQueryConditionControl : UserControl
{
	internal enum ConditionType
	{
		MatchKeyword,
		MatchActionTerm,
		MatchDictionary,
		CommonInSource,
		CommonClick,
		AdvancedMatch
	}

	private const string peopleDictionaryId = "PeopleNames";

	protected HtmlGenericControl conditionSeparator;

	protected DropDownList conditionType;

	protected HtmlGenericControl MatchKeyword;

	protected HtmlGenericControl MatchDictionary;

	protected HtmlGenericControl MatchActionTerm;

	protected HtmlGenericControl CommonInSource;

	protected HtmlGenericControl CommonClick;

	protected HtmlGenericControl AdvancedMatch;

	protected InputFormTextBox queryPhrases;

	protected InputFormRequiredFieldValidator queryPhrasesVal;

	protected AdSearchDropDownList dictionaryDropDown;

	protected System.Web.UI.WebControls.Label invalidDictError;

	protected HiddenField dictPersist;

	protected HiddenField dictSelected;

	protected System.Web.UI.WebControls.Label peopleDictDescr;

	protected LinkButton pickTaxonomyDict;

	protected RadioButtonWithChildren actionTermInDict;

	protected RadioButtonWithChildren actionTermInText;

	protected AdSearchDropDownList actionTermDict;

	protected System.Web.UI.WebControls.Label invalidActionDictError;

	protected HiddenField actionPersist;

	protected HiddenField actionSelected;

	protected LinkButton pickTaxonomyTerm;

	protected InputFormTextBox actionTerms;

	protected InputFormRequiredFieldValidator actionTermsVal;

	protected DropDownList sourcesDropDown;

	protected System.Web.UI.WebControls.Label invalidSourceError;

	protected DropDownList resultTypesDropDown;

	protected System.Web.UI.WebControls.Label invalidResultTypeError;

	protected RadioButtonWithChildren termInDictRadioAdv;

	protected RadioButtonWithChildren matchPhraseRadioAdv;

	protected RadioButtonWithChildren matchRegexRadioAdv;

	protected InputFormTextBox queryPhrasesAdv;

	protected InputFormRequiredFieldValidator queryPhrasesAdvVal;

	protected InputFormTextBox queryMatchRegexAdv;

	protected InputFormRequiredFieldValidator queryMatchRegexAdvVal;

	protected System.Web.UI.WebControls.Label invalidRegexError;

	protected AdSearchDropDownList dictionaryDropDownAdv;

	protected System.Web.UI.WebControls.Label invalidAdvDictError;

	protected System.Web.UI.WebControls.Label peopleDictDescrAdv;

	protected HiddenField dictPersistAdv;

	protected HiddenField dictSelectedAdv;

	protected HtmlGenericControl matchEntireQueryAdvSec;

	protected CheckBox matchEntireQueryAdv;

	protected HtmlGenericControl matchQueryStartAdvSec;

	protected CheckBox matchQueryStartAdv;

	protected HtmlGenericControl matchQueryEndAdvSec;

	protected CheckBox matchQueryEndAdv;

	protected HtmlGenericControl assignToSubjectActionAdvSec;

	protected RadioButton assignToSubjectActionAdv;

	protected HtmlGenericControl assignToActionSubjectAdvSec;

	protected RadioButton assignToActionSubjectAdv;

	protected HtmlGenericControl assignAllToSubjectAdvSec;

	protected RadioButton assignAllToSubjectAdv;

	protected LinkButton pickTaxonomyDictAdv;

	protected LinkButton removeCondition;

	protected HiddenField editConditionIdHidden;

	protected HiddenField captureGroupsHidden;

	internal bool DependencyFailedWithNoTaxonomy;

	internal QueryCondition Condition { get; set; }

	internal EditQueryRule.PageMode Mode { get; set; }

	internal bool ShowSeparator { get; set; }

	internal bool NewCondition { get; set; }

	internal SearchObjectOwner objectOwner { get; set; }

	internal Guid ssaId { get; set; }

	internal FederationManager SourceManager { get; set; }

	internal ResultItemTypeManager ItemTypeManager { get; set; }

	internal int ConditionId { get; set; }

	internal ConditionType CurrentConditionType => (ConditionType)Enum.Parse(typeof(ConditionType), conditionType.SelectedItem.Value, ignoreCase: false);

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		RegisterScripts();
		int num = 0;
		int num2 = 0;
		if (base.IsPostBack)
		{
			if (matchRegexRadioAdv != null && matchRegexRadioAdv.Checked)
			{
				ParseCaptureGroups();
			}
			else
			{
				captureGroupsHidden.Value = "";
			}
		}
		if (ShowSeparator)
		{
			conditionSeparator.Style["display"] = "block";
		}
		else
		{
			conditionSeparator.Style["display"] = "none";
		}
		InitScripts();
		if (base.IsPostBack && !NewCondition)
		{
			InitDictFromPersistData(dictPersist, dictSelected, dictionaryDropDown);
			InitDictFromPersistData(dictPersistAdv, dictSelectedAdv, dictionaryDropDownAdv);
			InitDictFromPersistData(actionPersist, actionSelected, actionTermDict);
			SetAdvancedConditionControls();
			InitConditionTypes();
			ProcessConditionType();
			InitQueryVariables();
			return;
		}
		if (base.IsPostBack && NewCondition)
		{
			conditionType.Focus();
		}
		if (!base.IsPostBack || NewCondition)
		{
			Microsoft.Office.Server.Search.Administration.IdNameData[] array = new Microsoft.Office.Server.Search.Administration.IdNameData[1];
			array[0].Id = "PeopleNames";
			array[0].Name = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_PeopleNames_Dict);
			dictPersist.Value = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeIdName(array));
			dictionaryDropDown.Items.Add(new ListItem(array[0].Name, array[0].Id));
			Microsoft.Office.Server.Search.Administration.IdNameData[] array2 = new Microsoft.Office.Server.Search.Administration.IdNameData[1];
			array2[0].Id = "PeopleNames";
			array2[0].Name = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_PeopleNames_Dict);
			dictPersistAdv.Value = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeIdName(array2));
			dictionaryDropDownAdv.Items.Add(new ListItem(array2[0].Name, array2[0].Id));
			List<ResultItemType> list = new List<ResultItemType>();
			foreach (ResultItemType resultItemType in ItemTypeManager.GetResultItemTypes(objectOwner, includeHigherLevel: true))
			{
				if (resultItemType.LogForQueryRules)
				{
					list.Add(resultItemType);
				}
			}
			list.Sort((ResultItemType t1, ResultItemType t2) => string.Compare(t1.Name, t2.Name, StringComparison.CurrentCultureIgnoreCase));
			foreach (ResultItemType item in list)
			{
				resultTypesDropDown.Items.Add(new ListItem(item.Name, item.InternalID.ToString()));
			}
			resultTypesDropDown.SelectedIndex = 0;
		}
		dictionaryDropDown.SelectedIndex = 0;
		dictSelected.Value = SPHttpUtility.NoEncode(num.ToString(CultureInfo.InvariantCulture));
		dictionaryDropDownAdv.SelectedIndex = 0;
		dictSelectedAdv.Value = SPHttpUtility.HtmlEncode(num2.ToString(CultureInfo.InvariantCulture));
		if (base.IsPostBack && !NewCondition)
		{
			return;
		}
		InitConditionTypes();
		SPFAdjustments();
		Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.PopulateResultSourceDropDownList(sourcesDropDown, SourceManager, objectOwner, objectOwner.Level);
		if (Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.IsSiteTenantized(SPContext.Current.Site))
		{
			HideRegex();
		}
		SetDefaultExtendedMatchControls();
		if (Condition != null)
		{
			editConditionIdHidden.Value = SPHttpUtility.HtmlEncode(Condition.Id.ToString());
			if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.Keyword && Condition.CreatedWithSimpleUI && ((Condition.SubjectTermsOrigin == BoundVariableOrigin.MatchedTerms && Condition.MatchingOptions == MatchingOptions.FullQuery) || (Condition.SubjectTermsOrigin == BoundVariableOrigin.Remainder && Condition.MatchingOptions == (MatchingOptions.ProperPrefix | MatchingOptions.ProperSuffix))))
			{
				KeywordCondition keywordCondition = Condition as KeywordCondition;
				string valueToEncode = string.Join(";", keywordCondition.Terms);
				if (keywordCondition.SubjectTermsOrigin == BoundVariableOrigin.MatchedTerms)
				{
					SelectConditionType(ConditionType.MatchKeyword);
					queryPhrases.Text = SPHttpUtility.NoEncode(valueToEncode);
				}
				else
				{
					SelectConditionType(ConditionType.MatchActionTerm);
					actionTermInText.Checked = true;
					actionTerms.Text = SPHttpUtility.NoEncode(valueToEncode);
				}
			}
			else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.PeopleName && Condition.CreatedWithSimpleUI)
			{
				SelectConditionType(ConditionType.MatchDictionary);
				dictionaryDropDown.SelectedIndex = 0;
			}
			else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.TaxonomyDictionary && Condition.CreatedWithSimpleUI && ((Condition.SubjectTermsOrigin != BoundVariableOrigin.Remainder && Condition.MatchingOptions == MatchingOptions.FullQuery) || (Condition.SubjectTermsOrigin == BoundVariableOrigin.Remainder && Condition.MatchingOptions == (MatchingOptions.ProperPrefix | MatchingOptions.ProperSuffix))))
			{
				TaxonomyDictionaryCondition taxonomyDictionaryCondition = Condition as TaxonomyDictionaryCondition;
				string value = string.Format(CultureInfo.InvariantCulture, "{0};{1};{2}", new object[3] { taxonomyDictionaryCondition.TermStoreId, taxonomyDictionaryCondition.TermSetId, taxonomyDictionaryCondition.TermId });
				if (taxonomyDictionaryCondition.SubjectTermsOrigin != BoundVariableOrigin.Remainder)
				{
					SelectConditionType(ConditionType.MatchDictionary);
					dictionaryDropDown.Items.Add(new ListItem(taxonomyDictionaryCondition.DisplayName, value));
					dictionaryDropDown.SelectedIndex = 1;
					dictPersist.Value = SPHttpUtility.NoEncode(GetDictionaryPersistData(dictionaryDropDown));
					dictSelected.Value = SPHttpUtility.NoEncode("1");
					ValidateDictionaryDropDown(dictionaryDropDown, dictPersist, invalidDictError);
					peopleDictDescr.Style["display"] = "none";
				}
				else
				{
					SelectConditionType(ConditionType.MatchActionTerm);
					actionTermInText.Checked = false;
					actionTermInDict.Checked = true;
					actionTermDict.Items.Add(new ListItem(taxonomyDictionaryCondition.DisplayName, value));
					actionTermDict.SelectedIndex = 0;
					actionPersist.Value = SPHttpUtility.NoEncode(GetDictionaryPersistData(actionTermDict));
					actionSelected.Value = SPHttpUtility.NoEncode("0");
					ValidateDictionaryDropDown(actionTermDict, actionPersist, invalidActionDictError);
				}
			}
			else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.CommonQuery)
			{
				CommonQueryCondition commonQueryCondition = Condition as CommonQueryCondition;
				SelectConditionType(ConditionType.CommonInSource);
				bool sourceFound = false;
				string b = commonQueryCondition.SourceId.ToString();
				for (int num3 = 0; num3 < sourcesDropDown.Items.Count; num3++)
				{
					if (string.Equals(sourcesDropDown.Items[num3].Value, b, StringComparison.OrdinalIgnoreCase))
					{
						sourcesDropDown.SelectedIndex = num3;
						sourceFound = true;
						break;
					}
				}
				ValidateSourceDropDown(sourcesDropDown, invalidSourceError, sourceFound);
			}
			else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.CommonlyClickedProperty)
			{
				CommonlyClickedPropertyCondition commonlyClickedPropertyCondition = Condition as CommonlyClickedPropertyCondition;
				SelectConditionType(ConditionType.CommonClick);
				if (commonlyClickedPropertyCondition.ResultItemTypeIds.Count > 1)
				{
					throw new ArgumentException();
				}
				if (commonlyClickedPropertyCondition.ResultItemTypeIds.Count == 1)
				{
					foreach (string propertyValue in commonlyClickedPropertyCondition.PropertyValues)
					{
						bool resultTypeFound = false;
						for (int num4 = 0; num4 < resultTypesDropDown.Items.Count; num4++)
						{
							if (string.Equals(resultTypesDropDown.Items[num4].Value, propertyValue, StringComparison.OrdinalIgnoreCase))
							{
								resultTypesDropDown.SelectedIndex = num4;
								resultTypeFound = true;
								break;
							}
						}
						ValidateResultTypeDropDown(resultTypesDropDown, invalidResultTypeError, resultTypeFound);
					}
				}
			}
			else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.RegularExpression)
			{
				SelectConditionType(ConditionType.AdvancedMatch);
				RegularExpressionCondition regularExpressionCondition = Condition as RegularExpressionCondition;
				queryMatchRegexAdv.Text = SPHttpUtility.NoEncode(regularExpressionCondition.Pattern);
				ParseCaptureGroups();
			}
			else
			{
				SelectConditionType(ConditionType.AdvancedMatch);
				if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.PeopleName)
				{
					termInDictRadioAdv.Checked = true;
					matchPhraseRadioAdv.Checked = false;
					if (matchRegexRadioAdv != null)
					{
						matchRegexRadioAdv.Checked = false;
					}
					dictionaryDropDownAdv.SelectedIndex = 0;
					matchQueryStartAdv.InputAttributes.Add("disabled", "disabled");
					matchQueryEndAdv.InputAttributes.Add("disabled", "disabled");
				}
				else if (Condition.Type == Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.TaxonomyDictionary)
				{
					termInDictRadioAdv.Checked = true;
					matchPhraseRadioAdv.Checked = false;
					if (matchRegexRadioAdv != null)
					{
						matchRegexRadioAdv.Checked = false;
					}
					TaxonomyDictionaryCondition taxonomyDictionaryCondition2 = Condition as TaxonomyDictionaryCondition;
					string value2 = string.Format(CultureInfo.InvariantCulture, "{0};{1};{2}", new object[3] { taxonomyDictionaryCondition2.TermStoreId, taxonomyDictionaryCondition2.TermSetId, taxonomyDictionaryCondition2.TermId });
					dictionaryDropDownAdv.Items.Add(new ListItem(taxonomyDictionaryCondition2.DisplayName, value2));
					dictionaryDropDownAdv.SelectedIndex = 1;
					dictPersistAdv.Value = SPHttpUtility.NoEncode(GetDictionaryPersistData(dictionaryDropDownAdv));
					dictSelectedAdv.Value = SPHttpUtility.NoEncode("1");
					ValidateDictionaryDropDown(dictionaryDropDownAdv, dictPersistAdv, invalidAdvDictError);
					matchQueryStartAdv.InputAttributes.Remove("disabled");
					matchQueryEndAdv.InputAttributes.Remove("disabled");
					peopleDictDescrAdv.Style["display"] = "none";
				}
				else
				{
					if (Condition.Type != Microsoft.Office.Server.Search.Query.Rules.QueryConditionType.Keyword)
					{
						ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryRule_CantEditInUI));
						return;
					}
					matchPhraseRadioAdv.Checked = true;
					termInDictRadioAdv.Checked = false;
					if (matchRegexRadioAdv != null)
					{
						matchRegexRadioAdv.Checked = false;
					}
					KeywordCondition keywordCondition2 = Condition as KeywordCondition;
					string valueToEncode2 = string.Join(";", keywordCondition2.Terms);
					queryPhrasesAdv.Text = SPHttpUtility.NoEncode(valueToEncode2);
					matchQueryStartAdv.InputAttributes.Remove("disabled");
					matchQueryEndAdv.InputAttributes.Remove("disabled");
				}
				matchEntireQueryAdv.Checked = (Condition.MatchingOptions & MatchingOptions.FullQuery) != 0;
				matchQueryStartAdv.Checked = (Condition.MatchingOptions & MatchingOptions.ProperPrefix) != 0;
				matchQueryEndAdv.Checked = (Condition.MatchingOptions & MatchingOptions.ProperSuffix) != 0;
				if (Condition.SubjectTermsOrigin == BoundVariableOrigin.MatchedTerms)
				{
					assignToSubjectActionAdv.Checked = true;
				}
				else if (Condition.SubjectTermsOrigin == BoundVariableOrigin.Remainder)
				{
					assignToActionSubjectAdv.Checked = true;
				}
				else if (Condition.SubjectTermsOrigin == BoundVariableOrigin.FullQuery)
				{
					assignAllToSubjectAdv.Checked = true;
				}
				SetAssignActionSubjectAdv();
			}
		}
		ProcessConditionType();
		InitQueryVariables();
	}

	public override void Focus()
	{
		conditionType.Focus();
	}

	private bool ValidateTaxonomyEntry(Guid termSetId, Guid termId)
	{
		if (termSetId == Guid.Empty)
		{
			return false;
		}
		TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
		if (taxonomySession == null)
		{
			DependencyFailedWithNoTaxonomy = true;
			return false;
		}
		Microsoft.SharePoint.Taxonomy.TermStore defaultKeywordsTermStore = taxonomySession.DefaultKeywordsTermStore;
		if (defaultKeywordsTermStore == null)
		{
			DependencyFailedWithNoTaxonomy = true;
			return false;
		}
		TermSet termSet = defaultKeywordsTermStore.GetTermSet(termSetId);
		if (termSet == null)
		{
			return false;
		}
		if (termId != Guid.Empty)
		{
			Term term = termSet.GetTerm(termId);
			if (term == null)
			{
				return false;
			}
		}
		return true;
	}

	private bool ValidateDictionaryDropDown(DropDownList dictList, HiddenField persist, System.Web.UI.WebControls.Label errorMessage)
	{
		errorMessage.Style["display"] = "none";
		if (dictList.SelectedItem != null && !string.Equals(dictList.SelectedItem.Value, "PeopleNames", StringComparison.Ordinal))
		{
			string[] array = dictList.SelectedItem.Value.Split(";".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
			Guid termSetId = new Guid(array[1]);
			Guid termId = new Guid(array[2]);
			if (!ValidateTaxonomyEntry(termSetId, termId))
			{
				int selectedIndex = dictList.SelectedIndex;
				string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_DictionaryMissingError);
				dictList.Items[selectedIndex].Text = text;
				Microsoft.Office.Server.Search.Administration.IdNameData[] array2 = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeIdName(persist.Value);
				array2[selectedIndex].Name = text;
				persist.Value = SPHttpUtility.NoEncode(GetDictionaryPersistData(dictList));
				errorMessage.Style["display"] = "block";
				return false;
			}
		}
		else if (dictList.SelectedItem == null)
		{
			errorMessage.Style["display"] = "block";
			return false;
		}
		return true;
	}

	private bool ValidateSourceDropDown(DropDownList sourceList, System.Web.UI.WebControls.Label errorMessage, bool sourceFound = true)
	{
		errorMessage.Style["display"] = "none";
		bool flag = true;
		Guid empty = Guid.Empty;
		if (!sourceFound)
		{
			flag = false;
		}
		else
		{
			empty = new Guid(sourceList.SelectedItem.Value);
			if (empty == Guid.Empty)
			{
				flag = false;
			}
			else
			{
				Source source = SourceManager.GetSource(empty, objectOwner);
				if (source == null)
				{
					flag = false;
					sourceList.Items[sourceList.SelectedIndex].Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_ResultSourceMissingError);
				}
			}
		}
		if (!flag)
		{
			if (!sourceFound)
			{
				sourceList.Items.Insert(0, new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_ResultSourceMissingError), Guid.Empty.ToString()));
				sourceList.SelectedIndex = 0;
			}
			errorMessage.Style["display"] = "block";
			return false;
		}
		errorMessage.Style["display"] = "none";
		return true;
	}

	private bool ValidateResultTypeDropDown(DropDownList resultTypeList, System.Web.UI.WebControls.Label errorMessage, bool resultTypeFound = true)
	{
		errorMessage.Style["display"] = "none";
		bool flag = true;
		Guid empty = Guid.Empty;
		if (!resultTypeFound)
		{
			flag = false;
		}
		else
		{
			empty = new Guid(resultTypeList.SelectedItem.Value);
			if (empty == Guid.Empty)
			{
				flag = false;
			}
			else
			{
				ResultItemType resultItemTypeByInternalID = ItemTypeManager.GetResultItemTypeByInternalID(empty, objectOwner);
				if (resultItemTypeByInternalID == null)
				{
					flag = false;
					resultTypeList.Items[resultTypeList.SelectedIndex].Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_ResultTypeMissingError);
				}
			}
		}
		if (!flag)
		{
			if (!resultTypeFound)
			{
				resultTypeList.Items.Insert(0, new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryRule_ResultTypeMissingError), Guid.Empty.ToString()));
				resultTypeList.SelectedIndex = 0;
			}
			errorMessage.Style["display"] = "block";
			return false;
		}
		errorMessage.Style["display"] = "none";
		return true;
	}

	private bool ValidateRegEx()
	{
		invalidRegexError.Style["display"] = "none";
		try
		{
			string text = queryMatchRegexAdv.Text.Trim();
			if (!string.IsNullOrEmpty(text))
			{
				new RegularExpressionCondition(null, Guid.Empty, text, createdWithSimpleUI: false);
			}
		}
		catch (ArgumentException ex)
		{
			captureGroupsHidden.Value = "";
			string valueToEncode = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_InvalidRegularExpression), new object[1] { ex.Message });
			invalidRegexError.Text = SPHttpUtility.HtmlEncode(valueToEncode);
			invalidRegexError.Style["display"] = "block";
			return false;
		}
		return true;
	}

	private void SelectConditionType(ConditionType condType)
	{
		string b = condType.ToString();
		for (int i = 0; i < conditionType.Items.Count; i++)
		{
			if (string.Equals(conditionType.Items[i].Value, b, StringComparison.OrdinalIgnoreCase))
			{
				conditionType.SelectedIndex = i;
				break;
			}
		}
	}

	private void InitConditionTypes()
	{
		if (conditionType.Items.Count == 0)
		{
			conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryRules_MatchesKeywordExactly_Text), ConditionType.MatchKeyword.ToString()));
			conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ConditionType_ActionTerm), ConditionType.MatchActionTerm.ToString()));
			if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
			{
				conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryRules_MatchesDictionaryExactly_Text), ConditionType.MatchDictionary.ToString()));
			}
			conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ConditionType_CommonInSource), ConditionType.CommonInSource.ToString()));
			conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ConditionType_CommonClick), ConditionType.CommonClick.ToString()));
			conditionType.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_ConditionType_Advanced), ConditionType.AdvancedMatch.ToString()));
		}
		InitConditionTypesToolTips();
	}

	private void InitConditionTypesToolTips()
	{
		int num = 0;
		if (conditionType.Items.Count > 0)
		{
			conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_MatchKeyword_Example_Label));
			conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_MatchActionTerm_Example_Label));
			if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
			{
				conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_MatchDictionary_Example_Label));
			}
			conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_CommonInSource_Example_Label));
			conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_CommonClick_Example_Label));
			conditionType.Items[num++].Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AdvancedMatch_Description_Label));
		}
	}

	private void SPFAdjustments()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			actionTermInText.Attributes.Add("style", "display:none");
			actionTermInDict.Visible = false;
			termInDictRadioAdv.Visible = false;
		}
	}

	private void InitScripts()
	{
		if (Mode != EditQueryRule.PageMode.ViewRuleMode)
		{
			removeCondition.Attributes.Add("onclick", "RemoveConditionClick(this,'" + SPHttpUtility.EcmaScriptStringLiteralEncode(ConditionId.ToString(CultureInfo.InvariantCulture)) + "');return false;");
			conditionType.Attributes.Add("onchange", "ConditionTypeChanged(this,'" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID.ToString(CultureInfo.InvariantCulture)) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(MatchKeyword.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesVal.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(MatchDictionary.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(MatchActionTerm.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(CommonInSource.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(CommonClick.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(AdvancedMatch.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchPhraseRadioAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesAdvVal.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode((matchRegexRadioAdv != null) ? matchRegexRadioAdv.ClientID : "") + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode((queryMatchRegexAdvVal != null) ? queryMatchRegexAdvVal.ClientID : "") + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermInText.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermsVal.ClientID) + "');");
			dictionaryDropDown.Attributes.Add("onchange", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); javascript:DictionaryChanged(this,'" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictSelected.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(peopleDictDescr.ClientID) + "');");
			pickTaxonomyDict.Attributes.Add("onclick", "javascript:OnPickTaxonomyDict('" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictionaryDropDown.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictPersist.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictSelected.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(peopleDictDescr.ClientID) + "','','','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(SearchObjectAdminPageBase.LevelParameterValues[objectOwner.Level]) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ssaId.ToString()) + "'); return false;");
			pickTaxonomyTerm.Attributes.Add("onclick", "javascript:OnPickTaxonomyDict('" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermDict.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionPersist.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionSelected.ClientID) + "','','','','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(SearchObjectAdminPageBase.LevelParameterValues[objectOwner.Level]) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ssaId.ToString()) + "'); return false;");
			termInDictRadioAdv.Attributes.Add("onclick", "javascript:return AdvTypeChanged('dict','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToSubjectActionAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesAdvVal.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode((queryMatchRegexAdvVal != null) ? queryMatchRegexAdvVal.ClientID : "") + "');");
			matchPhraseRadioAdv.Attributes.Add("onclick", "javascript:return AdvTypeChanged('phrase','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToSubjectActionAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesAdvVal.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode((queryMatchRegexAdvVal != null) ? queryMatchRegexAdvVal.ClientID : "") + "');");
			if (matchRegexRadioAdv != null && matchRegexRadioAdv.Visible)
			{
				matchRegexRadioAdv.Attributes.Add("onclick", "javascript:return AdvTypeChanged('regex','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToSubjectActionAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesAdvVal.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode((queryMatchRegexAdvVal != null) ? queryMatchRegexAdvVal.ClientID : "") + "');");
			}
			matchEntireQueryAdv.Attributes.Add("onclick", "javascript:var ret=ValidateOneSelected('" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "');\r\n                if (ret == true) {ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "')} return ret;");
			matchQueryStartAdv.Attributes.Add("onclick", "javascript:var ret=ValidateOneSelected('" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "');\r\n                if (ret == true) {ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "')} return ret;");
			matchQueryEndAdv.Attributes.Add("onclick", "javascript:var ret=ValidateOneSelected('" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "');\r\n                if (ret == true) {ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "')} return ret;");
			assignToSubjectActionAdv.Attributes.Add("onclick", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			assignToActionSubjectAdv.Attributes.Add("onclick", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			assignAllToSubjectAdv.Attributes.Add("onclick", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			actionTermInDict.Attributes.Add("onclick", "javascript:SetActionTermsVal('" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermInText.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermsVal.ClientID) + "'); ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			actionTermInText.Attributes.Add("onclick", "javascript:SetActionTermsVal('" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermInText.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermsVal.ClientID) + "'); ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			dictionaryDropDownAdv.Attributes.Add("onchange", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); javascript:DictionaryAdvChanged(this,'" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictSelectedAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(peopleDictDescrAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "');");
			pickTaxonomyDictAdv.Attributes.Add("onclick", "javascript:OnPickTaxonomyDict('" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictionaryDropDownAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictPersistAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictSelectedAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(peopleDictDescrAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(SearchObjectAdminPageBase.LevelParameterValues[objectOwner.Level]) + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(ssaId.ToString()) + "'); return false;");
			queryPhrases.Attributes.Add("OnChange", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			actionTerms.Attributes.Add("OnChange", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
			queryPhrasesAdv.Attributes.Add("OnChange", "javascript:ProcessConditionVars('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "'); return true;");
		}
	}

	private void SetAssignActionSubjectAdv()
	{
		string toolTip;
		if (matchEntireQueryAdv.Checked)
		{
			assignToActionSubjectAdv.InputAttributes.Add("disabled", "disabled");
			toolTip = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_DisabledText));
		}
		else
		{
			assignToActionSubjectAdv.InputAttributes.Remove("disabled");
			toolTip = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_Text));
		}
		assignToActionSubjectAdv.ToolTip = toolTip;
		assignToSubjectActionAdv.InputAttributes.Remove("disabled");
	}

	private void SetAdvancedConditionControls()
	{
		if (matchRegexRadioAdv != null && matchRegexRadioAdv.Checked)
		{
			SetDefaultExtendedMatchControls();
			return;
		}
		SetAssignActionSubjectAdv();
		if (termInDictRadioAdv.Checked && dictionaryDropDownAdv.SelectedIndex == 0)
		{
			matchQueryStartAdv.InputAttributes.Add("disabled", "disabled");
			matchQueryEndAdv.InputAttributes.Add("disabled", "disabled");
		}
		else
		{
			matchQueryStartAdv.InputAttributes.Remove("disabled");
			matchQueryStartAdv.InputAttributes.Remove("disabled");
		}
	}

	private void SetDefaultExtendedMatchControls()
	{
		if (!Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.IsSiteTenantized(SPContext.Current.Site))
		{
			matchEntireQueryAdv.InputAttributes.Remove("disabled");
			matchEntireQueryAdv.Checked = true;
			matchQueryStartAdv.InputAttributes.Add("disabled", "disabled");
			matchQueryStartAdv.Checked = false;
			matchQueryEndAdv.InputAttributes.Add("disabled", "disabled");
			matchQueryEndAdv.Checked = false;
			assignToActionSubjectAdv.InputAttributes.Add("disabled", "disabled");
			assignToActionSubjectAdv.Checked = false;
			assignAllToSubjectAdv.Checked = true;
		}
		else
		{
			matchPhraseRadioAdv.Checked = true;
			termInDictRadioAdv.Checked = false;
			matchEntireQueryAdv.InputAttributes.Remove("disabled");
			matchQueryStartAdv.InputAttributes.Remove("disabled");
			matchQueryEndAdv.InputAttributes.Remove("disabled");
		}
		assignToSubjectActionAdv.InputAttributes.Add("disabled", "disabled");
		assignToSubjectActionAdv.Checked = false;
		string toolTip = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_DisabledText));
		assignToActionSubjectAdv.ToolTip = toolTip;
	}

	private void HideRegex()
	{
		if (matchRegexRadioAdv != null)
		{
			matchRegexRadioAdv.Checked = false;
			matchRegexRadioAdv.Visible = false;
		}
	}

	private void ParseCaptureGroups()
	{
		try
		{
			List<string> list = new List<string>();
			string text = queryMatchRegexAdv.Text.Trim();
			if (!string.IsNullOrEmpty(text))
			{
				RegularExpressionCondition regularExpressionCondition = new RegularExpressionCondition(null, Guid.Empty, text, createdWithSimpleUI: false);
				foreach (BoundVariableDefinition boundVariable in regularExpressionCondition.BoundVariables)
				{
					if (boundVariable.Origin == BoundVariableOrigin.CaptureGroup)
					{
						list.Add(boundVariable.Name);
					}
				}
			}
			captureGroupsHidden.Value = SPHttpUtility.NoEncode(string.Join(";", list));
			invalidRegexError.Style["display"] = "none";
		}
		catch (ArgumentException ex)
		{
			captureGroupsHidden.Value = "";
			string valueToEncode = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_InvalidRegularExpression), new object[1] { ex.Message });
			invalidRegexError.Text = SPHttpUtility.HtmlEncode(valueToEncode);
			invalidRegexError.Style["display"] = "block";
		}
	}

	private static void InitDictFromPersistData(HiddenField persist, HiddenField selected, AdSearchDropDownList ddl)
	{
		ddl.Items.Clear();
		string value = persist.Value;
		Microsoft.Office.Server.Search.Administration.IdNameData[] array = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeIdName(value);
		if (array != null)
		{
			for (int i = 0; i < array.Length; i++)
			{
				ddl.Items.Add(new ListItem(array[i].Name, array[i].Id));
			}
			int selectedIndex = int.Parse(selected.Value);
			ddl.SelectedIndex = selectedIndex;
		}
	}

	private static string GetDictionaryPersistData(DropDownList ddl)
	{
		List<Microsoft.Office.Server.Search.Administration.IdNameData> list = new List<Microsoft.Office.Server.Search.Administration.IdNameData>();
		for (int i = 0; i < ddl.Items.Count; i++)
		{
			list.Add(new Microsoft.Office.Server.Search.Administration.IdNameData
			{
				Name = ddl.Items[i].Text,
				Id = ddl.Items[i].Value
			});
		}
		if (list.Count > 0)
		{
			return Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeIdName(list.ToArray());
		}
		return string.Empty;
	}

	protected void ProcessConditionType()
	{
		ConditionType currentConditionType = CurrentConditionType;
		bool flag = currentConditionType == ConditionType.MatchKeyword;
		MatchKeyword.Style["display"] = (flag ? "block" : "none");
		queryPhrasesVal.Enabled = flag & (Mode != EditQueryRule.PageMode.ViewRuleMode);
		bool flag2 = currentConditionType == ConditionType.MatchDictionary;
		MatchDictionary.Style["display"] = (flag2 ? "block" : "none");
		bool flag3 = currentConditionType == ConditionType.MatchActionTerm;
		MatchActionTerm.Style["display"] = (flag3 ? "block" : "none");
		bool flag4 = currentConditionType == ConditionType.CommonInSource;
		CommonInSource.Style["display"] = (flag4 ? "block" : "none");
		bool flag5 = currentConditionType == ConditionType.CommonClick;
		CommonClick.Style["display"] = (flag5 ? "block" : "none");
		bool flag6 = currentConditionType == ConditionType.AdvancedMatch;
		AdvancedMatch.Style["display"] = (flag6 ? "block" : "none");
		if (flag6)
		{
			bool enabled = matchPhraseRadioAdv.Checked;
			queryPhrasesAdvVal.Enabled = enabled;
			bool enabled2 = matchRegexRadioAdv != null && matchRegexRadioAdv.Checked;
			if (queryMatchRegexAdvVal != null)
			{
				queryMatchRegexAdvVal.Enabled = enabled2;
			}
			actionTermsVal.Enabled = false;
		}
		else if (flag3)
		{
			bool enabled3 = actionTermInText.Checked;
			actionTermsVal.Enabled = enabled3;
			queryPhrasesAdvVal.Enabled = false;
			if (queryMatchRegexAdvVal != null)
			{
				queryMatchRegexAdvVal.Enabled = false;
			}
		}
		else
		{
			actionTermsVal.Enabled = false;
			queryPhrasesAdvVal.Enabled = false;
			if (queryMatchRegexAdvVal != null)
			{
				queryMatchRegexAdvVal.Enabled = false;
			}
		}
	}

	internal void ProcessRuleCondition(int ind, QueryConditionCollection oldConditions)
	{
		string selectedValue = conditionType.SelectedValue;
		switch ((ConditionType)Enum.Parse(typeof(ConditionType), selectedValue, ignoreCase: true))
		{
		case ConditionType.MatchKeyword:
			ProcessKeywordCondition(ind, oldConditions);
			break;
		case ConditionType.MatchDictionary:
			ProcessDictionaryCondition(ind, oldConditions);
			break;
		case ConditionType.MatchActionTerm:
			ProcessActionTermCondition(ind, oldConditions);
			break;
		case ConditionType.CommonInSource:
			ProcessSourceCondition(ind, oldConditions);
			break;
		case ConditionType.CommonClick:
			ProcessCommonClickCondition(ind, oldConditions);
			break;
		case ConditionType.AdvancedMatch:
			ProcessAdvancedCondition(ind, oldConditions);
			break;
		}
	}

	protected bool IsSameId(Guid conditionId)
	{
		if (!string.IsNullOrEmpty(editConditionIdHidden.Value))
		{
			Guid guid = new Guid(editConditionIdHidden.Value);
			if (guid == conditionId)
			{
				return true;
			}
		}
		return false;
	}

	private KeywordCondition ProcessKeyword(int ind, QueryConditionCollection ruleConditions, string termText, bool simpleUI, out bool newCondition)
	{
		KeywordCondition keywordCondition = null;
		string[] terms = termText.Split(";".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
		if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
		{
			keywordCondition = ruleConditions[ind] as KeywordCondition;
		}
		if (keywordCondition != null && keywordCondition.CreatedWithSimpleUI == simpleUI)
		{
			keywordCondition.Terms = terms;
			keywordCondition.SubjectTermsOrigin = BoundVariableOrigin.MatchedTerms;
			newCondition = false;
		}
		else
		{
			keywordCondition = ruleConditions.CreateKeywordCondition(terms, simpleUI);
			newCondition = true;
		}
		return keywordCondition;
	}

	protected void ProcessKeywordCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool newCondition = false;
		KeywordCondition keywordCondition = ProcessKeyword(ind, ruleConditions, queryPhrases.Text, simpleUI: true, out newCondition);
		MatchingOptions matchingOptions = (MatchingOptions)0;
		matchingOptions = MatchingOptions.FullQuery;
		keywordCondition.MatchingOptions = matchingOptions;
		if (newCondition && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	private PeopleNameCondition ProcessPeopleName(int ind, QueryConditionCollection ruleConditions, bool simpleUI, out bool newCondition)
	{
		newCondition = false;
		PeopleNameCondition peopleNameCondition = null;
		if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
		{
			peopleNameCondition = ruleConditions[ind] as PeopleNameCondition;
		}
		if (peopleNameCondition == null || peopleNameCondition.CreatedWithSimpleUI == simpleUI)
		{
			peopleNameCondition = ruleConditions.CreatePeopleNameCondition(simpleUI);
			newCondition = true;
		}
		return peopleNameCondition;
	}

	private TaxonomyDictionaryCondition ProcessTaxonomyDictionary(int ind, QueryConditionCollection ruleConditions, string dictName, string dictData, bool simpleUI, out bool newCondition)
	{
		newCondition = false;
		TaxonomyDictionaryCondition taxonomyDictionaryCondition = null;
		string[] array = dictData.Split(";".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
		Guid guid = new Guid(array[1]);
		Guid guid2 = new Guid(array[2]);
		TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
		if (taxonomySession == null)
		{
			DependencyFailedWithNoTaxonomy = true;
			return null;
		}
		Microsoft.SharePoint.Taxonomy.TermStore defaultKeywordsTermStore = taxonomySession.DefaultKeywordsTermStore;
		if (defaultKeywordsTermStore == null)
		{
			DependencyFailedWithNoTaxonomy = true;
			return null;
		}
		TermSet termSet = defaultKeywordsTermStore.GetTermSet(guid);
		if (termSet == null)
		{
			return null;
		}
		Term term = null;
		if (guid2 != Guid.Empty)
		{
			term = termSet.GetTerm(guid2);
			if (term == null)
			{
				return null;
			}
		}
		if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
		{
			taxonomyDictionaryCondition = ruleConditions[ind] as TaxonomyDictionaryCondition;
		}
		if (taxonomyDictionaryCondition == null || taxonomyDictionaryCondition.CreatedWithSimpleUI != simpleUI || taxonomyDictionaryCondition.TermSetId != guid || taxonomyDictionaryCondition.TermId != guid2)
		{
			taxonomyDictionaryCondition = ((term == null) ? ruleConditions.CreateTaxonomyDictionaryCondition(termSet.Name, termSet, simpleUI) : ruleConditions.CreateTaxonomyDictionaryCondition(term.Name, term, simpleUI));
			newCondition = true;
		}
		return taxonomyDictionaryCondition;
	}

	protected void ProcessDictionaryCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool newCondition = false;
		if (string.Equals(dictionaryDropDown.SelectedItem.Value, "PeopleNames", StringComparison.Ordinal))
		{
			PeopleNameCondition peopleNameCondition = ProcessPeopleName(ind, ruleConditions, simpleUI: true, out newCondition);
			peopleNameCondition.SubjectTermsOrigin = BoundVariableOrigin.MatchedTerms;
		}
		else
		{
			string text = dictionaryDropDown.SelectedItem.Text;
			string value = dictionaryDropDown.SelectedItem.Value;
			TaxonomyDictionaryCondition taxonomyDictionaryCondition = ProcessTaxonomyDictionary(ind, ruleConditions, text, value, simpleUI: true, out newCondition);
			taxonomyDictionaryCondition.MatchingOptions = MatchingOptions.FullQuery;
			taxonomyDictionaryCondition.SubjectTermsOrigin = BoundVariableOrigin.MatchedTerms;
		}
		if (newCondition && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	protected void ProcessActionTermCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool newCondition = false;
		if (actionTermInDict.Checked)
		{
			string text = actionTermDict.SelectedItem.Text;
			string value = actionTermDict.SelectedItem.Value;
			TaxonomyDictionaryCondition taxonomyDictionaryCondition = ProcessTaxonomyDictionary(ind, ruleConditions, text, value, simpleUI: true, out newCondition);
			taxonomyDictionaryCondition.MatchingOptions = MatchingOptions.ProperPrefix | MatchingOptions.ProperSuffix;
			taxonomyDictionaryCondition.SubjectTermsOrigin = BoundVariableOrigin.Remainder;
		}
		else
		{
			KeywordCondition keywordCondition = null;
			keywordCondition = ProcessKeyword(ind, ruleConditions, actionTerms.Text, simpleUI: true, out newCondition);
			keywordCondition.MatchingOptions = MatchingOptions.ProperPrefix | MatchingOptions.ProperSuffix;
			keywordCondition.SubjectTermsOrigin = BoundVariableOrigin.Remainder;
		}
		if (newCondition && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	protected void ProcessSourceCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool flag = false;
		Guid sourceId = new Guid(sourcesDropDown.SelectedItem.Value);
		_ = sourcesDropDown.SelectedItem.Text;
		CommonQueryCondition commonQueryCondition = null;
		if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
		{
			commonQueryCondition = ruleConditions[ind] as CommonQueryCondition;
		}
		if (commonQueryCondition == null || !commonQueryCondition.CreatedWithSimpleUI)
		{
			commonQueryCondition = ruleConditions.CreateCommonQueryCondition(sourceId, createdWithSimpleUI: true);
			flag = true;
		}
		else
		{
			commonQueryCondition.SourceId = sourceId;
		}
		if (flag && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	protected void ProcessCommonClickCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool flag = false;
		string propertyName = "ResultItemType";
		string value = resultTypesDropDown.SelectedItem.Value;
		string[] propertyValues = value.Split(";".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
		CommonlyClickedPropertyCondition commonlyClickedPropertyCondition = null;
		if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
		{
			commonlyClickedPropertyCondition = ruleConditions[ind] as CommonlyClickedPropertyCondition;
		}
		if (commonlyClickedPropertyCondition == null || !commonlyClickedPropertyCondition.CreatedWithSimpleUI)
		{
			commonlyClickedPropertyCondition = ruleConditions.CreateCommonlyClickedPropertyCondition(propertyName, propertyValues, createdWithSimpleUI: true);
			flag = true;
		}
		else
		{
			commonlyClickedPropertyCondition.PropertyName = propertyName;
			commonlyClickedPropertyCondition.PropertyValues = propertyValues;
		}
		if (flag && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	protected void ProcessAdvancedCondition(int ind, QueryConditionCollection ruleConditions)
	{
		bool newCondition = false;
		QueryCondition queryCondition = null;
		bool flag = false;
		if (termInDictRadioAdv.Checked)
		{
			_ = dictionaryDropDownAdv.SelectedIndex;
			if (string.Equals(dictionaryDropDownAdv.SelectedItem.Value, "PeopleNames", StringComparison.Ordinal))
			{
				queryCondition = ProcessPeopleName(ind, ruleConditions, simpleUI: false, out newCondition);
			}
			else
			{
				string text = dictionaryDropDownAdv.SelectedItem.Text;
				string value = dictionaryDropDownAdv.SelectedItem.Value;
				queryCondition = ProcessTaxonomyDictionary(ind, ruleConditions, text, value, simpleUI: false, out newCondition);
				if (queryCondition == null)
				{
					return;
				}
			}
		}
		else if (matchPhraseRadioAdv.Checked)
		{
			queryCondition = ProcessKeyword(ind, ruleConditions, queryPhrasesAdv.Text, simpleUI: false, out newCondition);
		}
		else
		{
			RegularExpressionCondition regularExpressionCondition = null;
			string pattern = queryMatchRegexAdv.Text.Trim();
			try
			{
				if (ind < ruleConditions.Count && IsSameId(ruleConditions[ind].Id))
				{
					regularExpressionCondition = ruleConditions[ind] as RegularExpressionCondition;
				}
				if (regularExpressionCondition != null && !regularExpressionCondition.CreatedWithSimpleUI)
				{
					regularExpressionCondition.Pattern = pattern;
				}
				else
				{
					regularExpressionCondition = ruleConditions.CreateRegularExpressionCondition(pattern, createdWithSimpleUI: false);
					newCondition = true;
				}
				invalidRegexError.Style["display"] = "none";
			}
			catch (ArgumentException ex)
			{
				string valueToEncode = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_InvalidRegularExpression), new object[1] { ex.Message });
				invalidRegexError.Text = SPHttpUtility.HtmlEncode(valueToEncode);
				invalidRegexError.Style["display"] = "block";
				return;
			}
			queryCondition = regularExpressionCondition;
			flag = true;
		}
		MatchingOptions matchingOptions = (MatchingOptions)0;
		if (matchEntireQueryAdv.Checked)
		{
			matchingOptions |= MatchingOptions.FullQuery;
		}
		if (matchQueryStartAdv.Checked)
		{
			matchingOptions |= MatchingOptions.ProperPrefix;
		}
		if (matchQueryEndAdv.Checked)
		{
			matchingOptions |= MatchingOptions.ProperSuffix;
		}
		queryCondition.MatchingOptions = matchingOptions;
		if (!flag)
		{
			if (assignToSubjectActionAdv.Checked)
			{
				queryCondition.SubjectTermsOrigin = BoundVariableOrigin.MatchedTerms;
			}
			else if (assignToActionSubjectAdv.Checked)
			{
				queryCondition.SubjectTermsOrigin = BoundVariableOrigin.Remainder;
			}
			else if (assignAllToSubjectAdv.Checked)
			{
				queryCondition.SubjectTermsOrigin = BoundVariableOrigin.FullQuery;
			}
		}
		if (newCondition && ind != ruleConditions.Count - 1)
		{
			ruleConditions.MoveTo(ind, ruleConditions[ruleConditions.Count - 1]);
		}
	}

	internal bool ValidateDependencies()
	{
		DependencyFailedWithNoTaxonomy = false;
		string selectedValue = conditionType.SelectedValue;
		switch ((ConditionType)Enum.Parse(typeof(ConditionType), selectedValue, ignoreCase: true))
		{
		case ConditionType.MatchDictionary:
			return ValidateDictionaryDropDown(dictionaryDropDown, dictPersist, invalidDictError);
		case ConditionType.MatchActionTerm:
			if (actionTermInDict.Checked)
			{
				return ValidateDictionaryDropDown(actionTermDict, actionPersist, invalidActionDictError);
			}
			break;
		case ConditionType.CommonInSource:
			return ValidateSourceDropDown(sourcesDropDown, invalidSourceError);
		case ConditionType.CommonClick:
			return ValidateResultTypeDropDown(resultTypesDropDown, invalidResultTypeError);
		case ConditionType.AdvancedMatch:
			if (termInDictRadioAdv.Checked)
			{
				return ValidateDictionaryDropDown(dictionaryDropDownAdv, dictPersistAdv, invalidAdvDictError);
			}
			if (matchRegexRadioAdv != null && matchRegexRadioAdv.Checked)
			{
				return ValidateRegEx();
			}
			break;
		}
		return true;
	}

	internal void DisableControls()
	{
		bool flag = false;
		peopleDictDescr.Enabled = flag;
		invalidRegexError.Enabled = flag;
		peopleDictDescrAdv.Enabled = flag;
		removeCondition.Visible = flag;
		pickTaxonomyDictAdv.Visible = flag;
		pickTaxonomyTerm.Visible = flag;
		pickTaxonomyDict.Visible = flag;
		conditionType.Enabled = flag;
		queryPhrases.Enabled = flag;
		dictionaryDropDown.Enabled = flag;
		actionTermInDict.Enabled = flag;
		actionTermInText.Enabled = flag;
		actionTermDict.Enabled = flag;
		actionTerms.Enabled = flag;
		sourcesDropDown.Enabled = flag;
		resultTypesDropDown.Enabled = flag;
		termInDictRadioAdv.Enabled = flag;
		matchPhraseRadioAdv.Enabled = flag;
		if (matchRegexRadioAdv != null)
		{
			matchRegexRadioAdv.Enabled = flag;
		}
		queryPhrasesAdv.Enabled = flag;
		queryMatchRegexAdv.Enabled = flag;
		dictionaryDropDownAdv.Enabled = flag;
		matchEntireQueryAdv.Enabled = flag;
		matchQueryStartAdv.Enabled = flag;
		matchQueryEndAdv.Enabled = flag;
		assignToSubjectActionAdv.Enabled = flag;
		assignToActionSubjectAdv.Enabled = flag;
		assignAllToSubjectAdv.Enabled = flag;
	}

	protected void InitQueryVariables()
	{
		if (Visible)
		{
			string key = ClientID.ToString();
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("\r\n    var condId = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "';\r\n    var helpCtrl = new Object();\r\n    helpCtrl.conditionId = condId;\r\n    helpCtrl.conditionType = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(conditionType.ClientID) + "'\r\n    helpCtrl.queryPhrases = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrases.ClientID) + "'\r\n    helpCtrl.dictionaryDropDown = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictionaryDropDown.ClientID) + "'\r\n    helpCtrl.actionTermInDict = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermInDict.ClientID) + "'\r\n    helpCtrl.actionTermDict = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTermDict.ClientID) + "'\r\n    helpCtrl.actionTerms = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(actionTerms.ClientID) + "'\r\n    helpCtrl.termInDictRadioAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(termInDictRadioAdv.ClientID) + "'\r\n    helpCtrl.matchPhraseRadioAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchPhraseRadioAdv.ClientID) + "'\r\n    helpCtrl.matchRegexRadioAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode((matchRegexRadioAdv != null) ? matchRegexRadioAdv.ClientID : "") + "'\r\n    helpCtrl.captureGroupsHidden = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(captureGroupsHidden.ClientID) + "'\r\n    helpCtrl.matchEntireQueryAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchEntireQueryAdv.ClientID) + "'\r\n    helpCtrl.matchQueryStartAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryStartAdv.ClientID) + "'\r\n    helpCtrl.matchQueryEndAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(matchQueryEndAdv.ClientID) + "'\r\n    helpCtrl.assignToSubjectActionAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToSubjectActionAdv.ClientID) + "'\r\n    helpCtrl.assignToActionSubjectAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignToActionSubjectAdv.ClientID) + "'\r\n    helpCtrl.assignAllToSubjectAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(assignAllToSubjectAdv.ClientID) + "'\r\n    helpCtrl.dictionaryDropDownAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(dictionaryDropDownAdv.ClientID) + "'\r\n    helpCtrl.queryPhrasesAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryPhrasesAdv.ClientID) + "'\r\n    helpCtrl.queryMatchRegexAdv = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(queryMatchRegexAdv.ClientID) + "'\r\n\r\n    RegisterConditionHelp(helpCtrl);\r\n\r\n            ");
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key, stringBuilder.ToString());
		}
		else
		{
			string key2 = ClientID.ToString();
			StringBuilder stringBuilder2 = new StringBuilder();
			stringBuilder2.Append("\r\n    var condId = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ClientID) + "';\r\n    UnRegisterConditionHelp(condId);\r\n            ");
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key2, stringBuilder2.ToString());
		}
	}

	protected void RegisterScripts()
	{
		string key = "__EditQueryConditionControlScripts__";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("\r\n    function SetRadiobuttonTooltip(radBtn, tooltip)\r\n    {\r\n        radBtn.title = tooltip\r\n        var lbl = radBtn.nextSibling\r\n        lbl.title = tooltip\r\n    }\r\n\r\n    function RegisterConditionHelp(helpCtrl)\r\n    {\r\n        if (window.conditionsHelp == undefined)\r\n        {\r\n            window.conditionsHelp = new Array();\r\n        }\r\n\r\n        for (var cond in window.conditionsHelp)\r\n        {\r\n            if (window.conditionsHelp[cond].conditionId == helpCtrl.conditionId)\r\n            {\r\n                return;\r\n            }\r\n        }\r\n\r\n        window.conditionsHelp.push(helpCtrl);\r\n    }\r\n\r\n    function UnRegisterConditionHelp(conditionId)\r\n    {\r\n        if (window.conditionsHelp == undefined)\r\n        {\r\n            window.conditionsHelp = new Array();\r\n        }\r\n\r\n        for (var cond in window.conditionsHelp)\r\n        {\r\n            if (window.conditionsHelp[cond].conditionId == conditionId)\r\n            {\r\n                window.conditionsHelp.splice(cond, 1);\r\n                return;\r\n            }\r\n        }\r\n    }\r\n\r\n    function ShowHideCondition(conditionType, sectionType, secId)\r\n    {\r\n        var ctrl = document.getElementById(secId);\r\n\r\n        if (ctrl != undefined)\r\n        {\r\n            if (conditionType == sectionType)\r\n            {\r\n                ctrl.style.display = 'block';\r\n            }\r\n            else\r\n            {\r\n                ctrl.style.display = 'none';\r\n            }\r\n        }\r\n    }\r\n\r\n    function ConditionTypeChanged(conditionTypeCtrl, conditionId, kwId, kwValId, dictId, actionId, sourceId, clickId, advId, kwAdvSelId, kwAdvValId, regexAdvSelId, regexAdvValId, actTermsSelId, actionTermsValId)\r\n    {\r\n            \r\n        var conditionType = conditionTypeCtrl.options[conditionTypeCtrl.selectedIndex].value;\r\n\r\n        ShowHideCondition(conditionType, 'MatchKeyword', kwId);\r\n        var kwVal = document.getElementById(kwValId);\r\n        if (conditionType == 'MatchKeyword')\r\n        {\r\n            kwVal.enable = true; \r\n            ValidatorUpdateDisplay(kwVal);\r\n        }\r\n        else\r\n        {\r\n            ValidatorEnable(kwVal, false);\r\n        }\r\n\r\n        ShowHideCondition(conditionType, 'MatchDictionary', dictId);\r\n        ShowHideCondition(conditionType, 'MatchActionTerm', actionId);\r\n        ShowHideCondition(conditionType, 'CommonInSource', sourceId);\r\n        ShowHideCondition(conditionType, 'CommonClick', clickId);\r\n        ShowHideCondition(conditionType, 'AdvancedMatch', advId);\r\n\r\n        var actTermsVal = document.getElementById(actionTermsValId);\r\n        var kwAdvVal = document.getElementById(kwAdvValId);\r\n        var regexAdvVal = null;\r\n        if (regexAdvValId != '')\r\n        {\r\n            regexAdvVal = document.getElementById(regexAdvValId);\r\n        }\r\n\r\n        if (conditionType == 'AdvancedMatch')\r\n        {\r\n            var kwAdvSel = document.getElementById(kwAdvSelId);\r\n            if (kwAdvSel.checked)\r\n            {\r\n                kwAdvVal.enable = true; \r\n                ValidatorUpdateDisplay(kwAdvVal);\r\n            }\r\n            else\r\n            {\r\n                ValidatorEnable(kwAdvVal, false);\r\n            }\r\n\r\n            if (regexAdvSelId != '')\r\n            {\r\n                var regexAdvSel = document.getElementById(regexAdvSelId);\r\n                if (regexAdvSel != null)\r\n                {\r\n                    if (regexAdvSel.checked)\r\n                    {\r\n                        regexAdvVal.enable = true; \r\n                        ValidatorUpdateDisplay(regexAdvVal);\r\n                    }\r\n                    else\r\n                    {\r\n                        ValidatorEnable(regexAdvVal, false);\r\n                    }\r\n                }\r\n            }\r\n            ValidatorEnable(actTermsVal, false);\r\n        }\r\n        else if (conditionType == 'MatchActionTerm')\r\n        {\r\n            var actTermsSel = document.getElementById(actTermsSelId);\r\n            if (actTermsSel.checked)\r\n            {\r\n                actTermsVal.enable = true; \r\n                ValidatorUpdateDisplay(actTermsVal);\r\n            }\r\n            else\r\n            {\r\n                ValidatorEnable(actTermsVal, false);\r\n            }\r\n\r\n            ValidatorEnable(kwAdvVal, false);\r\n            if (regexAdvVal != null)\r\n            {\r\n                ValidatorEnable(regexAdvVal, false);\r\n            }\r\n        }\r\n        else\r\n        {\r\n            ValidatorEnable(actTermsVal, false);\r\n            ValidatorEnable(kwAdvVal, false);\r\n            if (regexAdvVal != null)\r\n            {\r\n                ValidatorEnable(regexAdvVal, false);\r\n            }\r\n        }\r\n\r\n        FillConditionVarsById(conditionId);\r\n    }\r\n\r\n    function RemoveConditionClick(ctrl, conditionId)\r\n    {\r\n        __doPostBack('__Page','removecondition=' + conditionId);\r\n    }\r\n\r\n    function DictionaryChanged(dropDown, dictSelectedId, peopleDictDescrId)\r\n    {\r\n        var selectedValue = dropDown.options[dropDown.selectedIndex].value;\r\n        var peopleDictDescr = document.getElementById(peopleDictDescrId);\r\n        \r\n        var persistedSelectedItem  = document.getElementById(dictSelectedId);\r\n        persistedSelectedItem.value = dropDown.selectedIndex\r\n\r\n        if (selectedValue == '" + SPHttpUtility.EcmaScriptStringLiteralEncode("PeopleNames") + "')\r\n        {\r\n            peopleDictDescr.style.display = 'block'\r\n        }\r\n        else\r\n        {\r\n            peopleDictDescr.style.display = 'none'\r\n        }\r\n    }\r\n\r\n    function DictionaryAdvChanged(dropDown, dictSelectedId, peopleDictDescrId, entireQeryId, startQueryId, endQueryId, allToSubjId, matchToActionId)\r\n    {\r\n        var selectedValue = dropDown.options[dropDown.selectedIndex].value;\r\n        var peopleDictDescr = document.getElementById(peopleDictDescrId);\r\n        var entireQery = document.getElementById(entireQeryId);\r\n        var startQuery = document.getElementById(startQueryId);\r\n        var endQuery = document.getElementById(endQueryId);\r\n\r\n        var persistedSelectedItem  = document.getElementById(dictSelectedId);\r\n        persistedSelectedItem.value = dropDown.selectedIndex\r\n\r\n        if (selectedValue == '" + SPHttpUtility.EcmaScriptStringLiteralEncode("PeopleNames") + "')\r\n        {\r\n            peopleDictDescr.style.display = 'block'\r\n            entireQery.checked = true\r\n            startQuery.checked = false\r\n            startQuery.disabled = true\r\n            endQuery.checked = false\r\n            endQuery.disabled = true\r\n        }\r\n        else\r\n        {\r\n            peopleDictDescr.style.display = 'none'\r\n            startQuery.disabled = false\r\n            endQuery.disabled = false\r\n        }\r\n\r\n        ValidateOneSelected(entireQeryId, startQueryId, endQueryId, allToSubjId, matchToActionId)\r\n    }\r\n\r\n    function ValidateOneSelected(entireQeryId, startQueryId, endQueryId, allToSubjId, matchToActionId)\r\n    {\r\n        var entireQery = document.getElementById(entireQeryId);\r\n        var startQuery = document.getElementById(startQueryId);\r\n        var endQuery = document.getElementById(endQueryId);\r\n        var allToSubj = document.getElementById(allToSubjId);\r\n        var matchToAction = document.getElementById(matchToActionId);\r\n\r\n        var checkedCount = 0\r\n        if (entireQery.checked == true)\r\n        {\r\n            checkedCount++;\r\n        }\r\n        if (startQuery.checked == true)\r\n        {\r\n            checkedCount++;\r\n        }\r\n        if (endQuery.checked == true)\r\n        {\r\n            checkedCount++;\r\n        }\r\n\r\n        if (checkedCount > 0)\r\n        {\r\n            if (entireQery.checked)\r\n            {\r\n                if (matchToAction.checked)\r\n                {\r\n                    allToSubj.checked = true\r\n                }\r\n\r\n                matchToAction.disabled = true\r\n                SetRadiobuttonTooltip(matchToAction, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_DisabledText)) + "')\r\n            }\r\n            else\r\n            {\r\n                matchToAction.disabled = false\r\n                SetRadiobuttonTooltip(matchToAction, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_Text)) + "')\r\n            }\r\n\r\n            return true;\r\n        }\r\n        return false;\r\n    }\r\n\r\n    function TaxonomyDictCallback(dialogResult, returnValue)\r\n    {\r\n        if (dialogResult == 1) //Ok was clicked on the dialog \r\n        {\r\n            // update dropdown with selected dictionary\r\n\r\n            // check if dictionary is already added\r\n\r\n            // dict control\r\n            var controlid = returnValue['ControlId'];\r\n            var ctrl = document.getElementById(controlid);\r\n\r\n            var displayName = returnValue['DisplayName'];\r\n\r\n            // dictData should be 'TermStoreId;TermSetId;TermId'\r\n            var dictData = returnValue['DictData'];\r\n\r\n            var selId = returnValue['selId'];\r\n            var selCtrl = document.getElementById(selId);\r\n\r\n            // get number of items\r\n            var count = ctrl.options.length\r\n            // get condition Id to process variables\r\n            var conditionId = returnValue['conditionId'];\r\n\r\n            // check if item already exist\r\n            for (var i = 0; i < count; i++)\r\n            {\r\n                if (ctrl.options[i].value == dictData)\r\n                {\r\n                    ctrl.selectedIndex = i;\r\n                    selCtrl.value = i;\r\n\r\n                    // update variables help\r\n                    FillConditionVarsById(conditionId);\r\n\r\n                    return;\r\n                }\r\n            }\r\n\r\n            // add new item to dropdown and make it active\r\n\r\n            var opt = document.createElement('option');\r\n            opt.text = displayName;\r\n            opt.value = dictData;\r\n\r\n            ctrl.options.add(opt);\r\n            ctrl.selectedIndex = count;\r\n\r\n            // persist dict selected value\r\n            selCtrl.value = count;\r\n\r\n            var persistId = returnValue['persistId'];\r\n            if (persistId != undefined && persistId != '')\r\n            {\r\n                // add dict to persistent data so it is not lost on postback\r\n                var persist = document.getElementById(persistId);\r\n                var data = new Array();\r\n                if (persist.value != undefined && persist.value != '')\r\n                {\r\n                    data = SP.ClientContext.get_current().parseObjectFromJsonString(persist.value, true);\r\n                }\r\n                var newDict = new Object();\r\n                newDict.Id = dictData;\r\n                newDict.Name = displayName;\r\n                data[data.length] = newDict;\r\n                persist.value = Sys.Serialization.JavaScriptSerializer.serialize(data);\r\n            }\r\n\r\n            // hide people dict description\r\n            var peopleDescr = returnValue['PeopleDescr'];\r\n            if (peopleDescr != undefined && peopleDescr != '')\r\n            {\r\n                var peopleNote = document.getElementById(peopleDescr);\r\n                peopleNote.style.display = 'none'\r\n\r\n                // start query match (or start or emd)\r\n                var startQueryId = returnValue['startQueryId'];\r\n                if (startQueryId != undefined && startQueryId != '')\r\n                {\r\n                    var ctrl = document.getElementById(startQueryId);\r\n                    ctrl.disabled = false;\r\n                }\r\n\r\n                // end query match\r\n                var endQueryId = returnValue['endQueryId'];\r\n                if (endQueryId != undefined && endQueryId != '')\r\n                {\r\n                    var ctrl = document.getElementById(endQueryId);\r\n                    ctrl.disabled = false;\r\n                }\r\n\r\n            }\r\n\r\n            // update variables help\r\n            FillConditionVarsById(conditionId);\r\n\r\n        }\r\n    }\r\n\r\n    function OnPickTaxonomyDict(dictDropDownId, persistId, dictSelectedId, peopleDescr, startQueryId, endQueryId, conditionId, level, ssa)\r\n    {\r\n        var dialogOptions = {width:700, height:350};\r\n" + ((objectOwner.Level != SearchObjectLevel.Ssa) ? "\r\nSP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(\"QueryRuleTaxonomy.aspx?mode=dict&controlid=\" + dictDropDownId + \"&persistId=\" + persistId + \"&selId=\" + dictSelectedId + \"&peopleDescr=\" + peopleDescr + \"&startQueryId=\" + startQueryId + \"&endQueryId=\" + endQueryId + \"&level=\" + level + \"&ssa=\" + ssa + \"&conditionId=\" + conditionId, dialogOptions,TaxonomyDictCallback,null); });\r\n" : "\r\n SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(\"QueryRuleTaxonomy.aspx?mode=dict&controlid=\" + dictDropDownId + \"&persistId=\" + persistId + \"&selId=\" + dictSelectedId + \"&peopleDescr=\" + peopleDescr + \"&startQueryId=\" + startQueryId + \"&endQueryId=\" + endQueryId + \"&level=\" + level + \"&ssa=\" + ssa + \"&appid=\" + ssa + \"&conditionId=\" + conditionId, dialogOptions,TaxonomyDictCallback,null); });\r\n") + "  }\r\n\r\n    function AddPropertyCallback(dialogResult, returnValue)\r\n    {\r\n        if (dialogResult == 1) //Ok was clicked on the dialog \r\n        {\r\n            // if new property were added       \r\n            if(returnValue)\r\n            {\r\n                // only new properties are returned from popups\r\n\r\n                // property control\r\n                var ctrlId = returnValue['ControlId'];\r\n                var ctrl = document.getElementById(ctrlId);\r\n\r\n                // add new property\r\n                var newProp = returnValue['NewPropertyValues'];\r\n\r\n                // ensure last ';' in current list\r\n                var curProp = ctrl.Text.replace(/\\s*$/, '');\r\n                if (curProp.length > 0 && curProp[curProp.length-1] != ';')\r\n                {\r\n                    curProp += '; '\r\n                }\r\n\r\n                ctrl.Text = curProp + newProp\r\n            }\r\n        }\r\n    }\r\n\r\n    function AdvTypeChanged(type, conditionId, matchAllId, matchStartId, matchEndId, assignSubjectActionId, assignActionSubjectId, assignAllSubjectId, queryPhraseValId, regExValId)\r\n    {\r\n        var matchAll = document.getElementById(matchAllId);\r\n        var matchStart = document.getElementById(matchStartId);\r\n        var matchEnd = document.getElementById(matchEndId);\r\n        var assignSubjectAction = document.getElementById(assignSubjectActionId);\r\n        var assignActionSubject = document.getElementById(assignActionSubjectId);\r\n        var assignAllSubject = document.getElementById(assignAllSubjectId);\r\n        var queryPhraseVal = document.getElementById(queryPhraseValId);\r\n        var regExVal = null;\r\n        if (regExValId != '')\r\n        {\r\n            regExVal = document.getElementById(regExValId);\r\n        }\r\n\r\n        if (type == 'regex')\r\n        {\r\n            matchAll.disabled = false;\r\n            matchAll.checked = true;\r\n            matchStart.disabled = true;\r\n            matchStart.checked = false;\r\n            matchEnd.disabled = true;\r\n            matchEnd.checked = false;\r\n            assignSubjectAction.disabled = true;\r\n            assignActionSubject.disabled = true;\r\n            SetRadiobuttonTooltip(assignActionSubject, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_DisabledText)) + "')\r\n\r\n            assignAllSubject.disabled = false;\r\n            assignAllSubject.checked = true;\r\n            ValidatorEnable(queryPhraseVal, false);\r\n        \r\n            regExVal.enable = true; \r\n            ValidatorUpdateDisplay(regExVal);\r\n        }\r\n        else if (type == 'dict')\r\n        {\r\n            matchAll.disabled = false;\r\n            matchAll.checked = true;\r\n            matchStart.disabled = true;\r\n            matchStart.checked = false;\r\n            matchEnd.disabled = true;\r\n            matchEnd.checked = false;\r\n            assignSubjectAction.disabled = false;\r\n            assignActionSubject.disabled = false;\r\n            SetRadiobuttonTooltip(assignActionSubject, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_Text)) + "')\r\n            assignAllSubject.disabled = false;\r\n            ValidatorEnable(queryPhraseVal, false);\r\n            if (regExVal != null)\r\n            {\r\n                ValidatorEnable(regExVal, false);\r\n            }\r\n        }\r\n        else\r\n        {\r\n            matchAll.disabled = false;\r\n            matchStart.disabled = false;\r\n            matchEnd.disabled = false;\r\n            assignSubjectAction.disabled = false;\r\n            assignActionSubject.disabled = false;\r\n            SetRadiobuttonTooltip(assignActionSubject, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryCondition_AssignToActionSubject_Text)) + "')\r\n            assignAllSubject.disabled = false;\r\n\r\n            queryPhraseVal.enable = true; \r\n            ValidatorUpdateDisplay(queryPhraseVal);\r\n\r\n            if (regExVal != null)\r\n            {\r\n               ValidatorEnable(regExVal, false);\r\n            }\r\n        }\r\n\r\n        ValidateOneSelected(matchAllId, matchStartId, matchEndId, assignAllSubjectId, assignActionSubjectId);\r\n\r\n        ProcessConditionVars(conditionId);\r\n\r\n        return true;\r\n    }\r\n\r\n    function ProcessConditionVars(conditionId)\r\n    {\r\n        FillConditionVarsById(conditionId);\r\n    }\r\n\r\n    function SetActionTermsVal(actionTermsInTextId, actionTermsInTextValId)\r\n    {\r\n        var actionTermsInTextBtn = document.getElementById(actionTermsInTextId);\r\n        var actionTermsInTextVal = document.getElementById(actionTermsInTextValId);\r\n\r\n        if (actionTermsInTextBtn.checked)\r\n        {\r\n            actionTermsInTextVal.enable = true; \r\n            ValidatorUpdateDisplay(actionTermsInTextVal);\r\n        }\r\n        else\r\n        {\r\n            ValidatorEnable(actionTermsInTextVal, false);\r\n        }\r\n    }\r\n            ");
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key, stringBuilder.ToString());
		}
	}
}
