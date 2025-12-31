using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;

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

	protected Microsoft.SharePoint.WebControls.InputFormTextBox descriptionTextBox;

	protected Label propertyTypeLabel;

	protected Label pageLevelErrorLabel;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton textRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton integerRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton decimalRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton dateTimeRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton yesNoRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton doubleRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton binaryRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton includeAllRadioButton;

	protected Microsoft.SharePoint.WebControls.InputFormRadioButton includeSingleRadioButton;

	protected ListBox mappedPropertiesListBox;

	protected Button moveUpButton;

	protected Button moveDownButton;

	protected Button addMappingButton;

	protected Button removeMappingButton;

	protected Button advancedSettingsButton;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox searchableCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox queryableCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox safeForAnonymousCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox retrievableCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox tokenNormalizationCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox completeMatchingCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox multivalueCheckBox;

	protected Button okButton;

	protected Button cancelButton;

	protected DropDownList refinerTypeDropDownList;

	protected DropDownList sortableTypeDropDownList;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox aliasTextBox;

	protected Microsoft.SharePoint.WebControls.InputFormSection OOTBEntityExtractionSection;

	protected Microsoft.SharePoint.WebControls.InputFormSection customEntityExtractionSection;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox companyExtractionCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExactExtractionCustomCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExtractionCustom1CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExtractionCustom2CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExtractionCustom3CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExtractionCustom4CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordPartExtractionCustom5CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExactExtractionCustomCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExtractionCustom1CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExtractionCustom2CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExtractionCustom3CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExtractionCustom4CheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox wordExtractionCustom5CheckBox;

	private Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction action;

	private ManagedPropertyInfo property;

	private ManagedDataType type;

	private string parentUrl;

	private readonly Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper helper;

	Literal Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageTitle => pageTitle;

	Literal Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageHeader => pageHeader;

	SPPageStatusSetter Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.PageStatus => pageStatus;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.ParentUrlHiddenTextBox => parentUrlHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MappingsHiddenTextBox => mappingsHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.FullTextIndexHiddenTextBox => fullTextIndexHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WeightGroupHiddenTextBox => weightGroupHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.NameTextBox => nameTextBox;

	Microsoft.SharePoint.WebControls.InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DescriptionTextBox => descriptionTextBox;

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

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.TextRadioButton => textRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IntegerRadioButton => integerRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DecimalRadioButton => decimalRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DateTimeRadioButton => dateTimeRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.YesNoRadioButton => yesNoRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.DoubleRadioButton => doubleRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.BinaryRadioButton => binaryRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IncludeAllRadioButton => includeAllRadioButton;

	Microsoft.SharePoint.WebControls.InputFormRadioButton Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.IncludeSingleRadioButton => includeSingleRadioButton;

	ListBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MappedPropertiesListBox => mappedPropertiesListBox;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MoveUpButton => moveUpButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MoveDownButton => moveDownButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AddMappingButton => addMappingButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.RemoveMappingButton => removeMappingButton;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AdvancedSettingsButton => advancedSettingsButton;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SearchableCheckBox => searchableCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.QueryableCheckBox => queryableCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SafeForAnonymousCheckBox => safeForAnonymousCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.RetrievableCheckBox => retrievableCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.TokenNormalizationCheckBox => tokenNormalizationCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CompleteMatchingCheckBox => completeMatchingCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.MultivalueCheckBox => multivalueCheckBox;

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

	Microsoft.SharePoint.WebControls.InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.AliasTextBox => aliasTextBox;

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

	Microsoft.SharePoint.WebControls.InputFormSection Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CustomEntityExtractionSection => customEntityExtractionSection;

	Microsoft.SharePoint.WebControls.InputFormSection Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.OOTBEntityExtractionSection => OOTBEntityExtractionSection;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.CompanyExtractionCheckBox => companyExtractionCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExactExtractionCustomCheckBox => wordPartExactExtractionCustomCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom1CheckBox => wordPartExtractionCustom1CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom2CheckBox => wordPartExtractionCustom2CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom3CheckBox => wordPartExtractionCustom3CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom4CheckBox => wordPartExtractionCustom4CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordPartExtractionCustom5CheckBox => wordPartExtractionCustom5CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExactExtractionCustomCheckBox => wordExactExtractionCustomCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom1CheckBox => wordExtractionCustom1CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom2CheckBox => wordExtractionCustom2CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom3CheckBox => wordExtractionCustom3CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom4CheckBox => wordExtractionCustom4CheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.WordExtractionCustom5CheckBox => wordExtractionCustom5CheckBox;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.SchemaMgr => SchemaManager;

	SearchObjectLevel? Microsoft.Office.Server.Search.Internal.UI.IManagedPropertyPage.Level => SchemaAdminPageBase.RequestLevel;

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

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (helper.OnLoad(e))
		{
			string text;
			if (action == Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction.Edit || action == Microsoft.Office.Server.Search.Internal.UI.ManagedPropertyPageHelper.PageAction.Promote)
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_Edit_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name });
				text += property.Name;
			}
			else
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_Add_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name });
			}
			text = SPHttpUtility.HtmlEncode(text);
			pageTitle.Text = text;
			pageHeader.Text = text;
		}
	}
}
