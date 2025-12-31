using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CrawledPropertyPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage
{
	protected SPPageStatusSetter pageStatus;

	protected TextBox parentUrlHiddenTextBox;

	protected TextBox mappingsHiddenTextBox;

	protected TextBox deletedMappingsHiddenTextBox;

	protected Literal nameAndInformation;

	protected ListBox mappedPropertiesListBox;

	protected Button addMappingButton;

	protected Button removeMappingButton;

	protected InputFormCheckBox mapToContentCheckBox;

	protected Button okButton;

	protected Button cancelButton;

	protected Label pageLevelErrorLabel;

	private CrawledPropertyInfo property;

	private Microsoft.Office.Server.Search.Internal.UI.CrawledPropertyPageHelper helper;

	SPPageStatusSetter Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.PageStatus => pageStatus;

	Literal Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.PageTitle => pageTitle;

	Literal Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.PageHeader => pageHeader;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.ParentUrlHiddenTextBox => parentUrlHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.MappingsHiddenTextBox => mappingsHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.DeletedMappingsHiddenTextBox => deletedMappingsHiddenTextBox;

	Literal Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.NameAndInformation => nameAndInformation;

	ListBox Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.MappedPropertiesListBox => mappedPropertiesListBox;

	Button Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.AddMappingButton => addMappingButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.RemoveMappingButton => removeMappingButton;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.MapToContentCheckBox => mapToContentCheckBox;

	Button Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.OkButton => okButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.CancelButton => cancelButton;

	Label Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.PageLevelErrorLabel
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

	CrawledPropertyInfo Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.Property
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

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.SchemaMgr => SchemaManager;

	string Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.Title
	{
		get
		{
			SearchObjectLevel? pageLevel = _PageLevel;
			string text = SPHttpUtility.HtmlEncode((pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue) ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_CrawledProperty_View_PageTitle_Text) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_CrawledProperty_Edit_PageTitle_Text));
			text += ((property != null) ? property.Name : string.Empty);
			return SPHttpUtility.HtmlEncode(text);
		}
	}

	void Microsoft.Office.Server.Search.Internal.UI.ICrawledPropertyPage.SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType type)
	{
		SetActiveToolbar(type);
	}

	public CrawledPropertyPage()
	{
		property = null;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		helper = new Microsoft.Office.Server.Search.Internal.UI.CrawledPropertyPageHelper(this, this, base.FormatPageUrl, _PageLevel);
		helper.OnLoad();
		helper.ApplyInputRestrictionPolicy();
	}
}
