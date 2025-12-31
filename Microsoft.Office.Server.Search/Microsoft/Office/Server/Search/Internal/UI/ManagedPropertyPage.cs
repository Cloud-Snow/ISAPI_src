using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManagedPropertyPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage
{
	protected SPPageStatusSetter pageStatus;

	protected TextBox parentUrlHiddenTextBox;

	protected TextBox mappingsHiddenTextBox;

	protected TextBox fullTextIndexHiddenTextBox;

	protected TextBox weightGroupHiddenTextBox;

	protected TextBox nameTextBox;

	protected InputFormTextBox descriptionTextBox;

	protected Label propertyTypeLabel;

	protected Label pageLevelErrorLabel;

	protected InputFormRadioButton textRadioButton;

	protected InputFormRadioButton integerRadioButton;

	protected InputFormRadioButton decimalRadioButton;

	protected InputFormRadioButton dateTimeRadioButton;

	protected InputFormRadioButton yesNoRadioButton;

	protected InputFormRadioButton doubleRadioButton;

	protected InputFormRadioButton binaryRadioButton;

	protected InputFormRadioButton includeAllRadioButton;

	protected InputFormRadioButton includeSingleRadioButton;

	protected ListBox mappedPropertiesListBox;

	protected Button moveUpButton;

	protected Button moveDownButton;

	protected Button addMappingButton;

	protected Button removeMappingButton;

	protected Button advancedSettingsButton;

	protected InputFormCheckBox searchableCheckBox;

	protected InputFormCheckBox queryableCheckBox;

	protected InputFormCheckBox safeForAnonymousCheckBox;

	protected InputFormCheckBox retrievableCheckBox;

	protected InputFormCheckBox tokenNormalizationCheckBox;

	protected InputFormCheckBox completeMatchingCheckBox;

	protected InputFormCheckBox multivalueCheckBox;

	protected Button okButton;

	protected Button cancelButton;

	protected DropDownList refinerTypeDropDownList;

	protected DropDownList sortableTypeDropDownList;

	protected InputFormTextBox aliasTextBox;

	protected InputFormSection OOTBEntityExtractionSection;

	protected InputFormSection customEntityExtractionSection;

	protected InputFormCheckBox companyExtractionCheckBox;

	protected InputFormCheckBox wordPartExactExtractionCustomCheckBox;

	protected InputFormCheckBox wordPartExtractionCustom1CheckBox;

	protected InputFormCheckBox wordPartExtractionCustom2CheckBox;

	protected InputFormCheckBox wordPartExtractionCustom3CheckBox;

	protected InputFormCheckBox wordPartExtractionCustom4CheckBox;

	protected InputFormCheckBox wordPartExtractionCustom5CheckBox;

	protected InputFormCheckBox wordExactExtractionCustomCheckBox;

	protected InputFormCheckBox wordExtractionCustom1CheckBox;

	protected InputFormCheckBox wordExtractionCustom2CheckBox;

	protected InputFormCheckBox wordExtractionCustom3CheckBox;

	protected InputFormCheckBox wordExtractionCustom4CheckBox;

	protected InputFormCheckBox wordExtractionCustom5CheckBox;

	private Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction action;

	private ManagedPropertyInfo property;

	private ManagedDataType type;

	private string parentUrl;

	private Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper helper;

	Literal Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageTitle => pageTitle;

	Literal Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageHeader => pageHeader;

	SPPageStatusSetter Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageStatus => pageStatus;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.ParentUrlHiddenTextBox => parentUrlHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MappingsHiddenTextBox => mappingsHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.FullTextIndexHiddenTextBox => fullTextIndexHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WeightGroupHiddenTextBox => weightGroupHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.NameTextBox => nameTextBox;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DescriptionTextBox => descriptionTextBox;

	Label Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PropertyTypeLabel => propertyTypeLabel;

	Label Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageLevelErrorLabel
	{
		get
		{
			return pageLevelErrorLabel;
		}
		set
		{
			pageLevelErrorLabel = value;
		}
	}

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.TextRadioButton => textRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IntegerRadioButton => integerRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DecimalRadioButton => decimalRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DateTimeRadioButton => dateTimeRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.YesNoRadioButton => yesNoRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DoubleRadioButton => doubleRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.BinaryRadioButton => binaryRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IncludeAllRadioButton => includeAllRadioButton;

	InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IncludeSingleRadioButton => includeSingleRadioButton;

	ListBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MappedPropertiesListBox => mappedPropertiesListBox;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MoveUpButton => moveUpButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MoveDownButton => moveDownButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AddMappingButton => addMappingButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.RemoveMappingButton => removeMappingButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AdvancedSettingsButton => advancedSettingsButton;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SearchableCheckBox => searchableCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.QueryableCheckBox => queryableCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SafeForAnonymousCheckBox => safeForAnonymousCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.RetrievableCheckBox => retrievableCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.TokenNormalizationCheckBox => tokenNormalizationCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CompleteMatchingCheckBox => completeMatchingCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MultivalueCheckBox => multivalueCheckBox;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.OkButton
	{
		get
		{
			return okButton;
		}
		set
		{
			okButton = value;
		}
	}

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CancelButton
	{
		get
		{
			return cancelButton;
		}
		set
		{
			cancelButton = value;
		}
	}

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.RefinerTypeDropDownList => refinerTypeDropDownList;

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SortableTypeDropDownList => sortableTypeDropDownList;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AliasTextBox => aliasTextBox;

	Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.Action
	{
		get
		{
			return action;
		}
		set
		{
			action = value;
		}
	}

	ManagedPropertyInfo Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.Property
	{
		get
		{
			return property;
		}
		set
		{
			property = value;
		}
	}

	ManagedDataType Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.Type
	{
		get
		{
			return type;
		}
		set
		{
			type = value;
		}
	}

	string Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.ParentUrl
	{
		get
		{
			return parentUrl;
		}
		set
		{
			parentUrl = value;
		}
	}

	InputFormSection Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.OOTBEntityExtractionSection => OOTBEntityExtractionSection;

	InputFormSection Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CustomEntityExtractionSection => customEntityExtractionSection;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CompanyExtractionCheckBox => companyExtractionCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExactExtractionCustomCheckBox => wordPartExactExtractionCustomCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom1CheckBox => wordPartExtractionCustom1CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom2CheckBox => wordPartExtractionCustom2CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom3CheckBox => wordPartExtractionCustom3CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom4CheckBox => wordPartExtractionCustom4CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom5CheckBox => wordPartExtractionCustom5CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExactExtractionCustomCheckBox => wordExactExtractionCustomCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom1CheckBox => wordExtractionCustom1CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom2CheckBox => wordExtractionCustom2CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom3CheckBox => wordExtractionCustom3CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom4CheckBox => wordExtractionCustom4CheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom5CheckBox => wordExtractionCustom5CheckBox;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SchemaMgr => SchemaManager;

	SearchObjectLevel? Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.Level => _PageLevel;

	void Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType pageType)
	{
		SetActiveToolbar(pageType);
	}

	public ManagedPropertyPage()
	{
		action = Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction.Create;
		property = null;
		type = ManagedDataType.Text;
		helper = new Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper(this, base.FormatPageUrl, UseSimpleSchemaUI);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (helper.OnLoad(e))
		{
			string text;
			if (action == Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction.Edit || action == Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction.Promote)
			{
				SearchObjectLevel? pageLevel = _PageLevel;
				text = SPHttpUtility.HtmlEncode((pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue) ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_ManagedProperty_View_PageTitle_Text) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_ManagedProperty_Edit_PageTitle_Text));
				text += property.Name;
			}
			else
			{
				text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_ManagedProperty_Add_PageTitle_Text));
			}
			text = SPHttpUtility.HtmlEncode(text);
			pageTitle.Text = text;
			pageHeader.Text = text;
		}
	}
}
