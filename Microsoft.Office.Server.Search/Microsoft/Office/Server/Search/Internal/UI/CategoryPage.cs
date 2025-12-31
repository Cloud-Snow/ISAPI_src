using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CategoryPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.ICategoryPage
{
	protected TextBox parentUrlHiddenTextBox;

	protected InputFormTextBox nameTextBox;

	protected InputFormCheckBox mapToContentCheckBox;

	protected InputFormCheckBox searchableCheckBox;

	protected InputFormCheckBox queryableCheckBox;

	protected InputFormCheckBox retrievableCheckBox;

	protected Button deleteUnmappedButton;

	protected Label pageLevelInformation;

	protected Label pageLevelErrorLabel;

	protected Button okButton;

	protected Button cancelButton;

	private CategoryInfo category;

	private string parentUrl;

	private Microsoft.Office.Server.Search.Internal.UI.CategoryPageHelper helper;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.SchemaMgr => SchemaManager;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.ParentUrlHiddenTextBox => parentUrlHiddenTextBox;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.NameTextBox => nameTextBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.MapToContentCheckBox => mapToContentCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.SearchableCheckBox => searchableCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.QueryableCheckBox => queryableCheckBox;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.RetrievableCheckBox => retrievableCheckBox;

	Button Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.DeleteUnmappedButton => deleteUnmappedButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.OkButton => okButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.CancelButton => cancelButton;

	CategoryInfo Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.Category
	{
		get
		{
			return category;
		}
		set
		{
			category = value;
		}
	}

	string Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.ParentUrl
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

	Label Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.PageLevelInformation
	{
		get
		{
			return pageLevelInformation;
		}
		set
		{
			pageLevelInformation = value;
		}
	}

	Label Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.PageLevelErrorLabel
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

	public CategoryPage()
	{
		category = null;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		helper = new Microsoft.Office.Server.Search.Internal.UI.CategoryPageHelper(this, this, base.FormatPageUrl);
		helper.Onload();
		string text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_ViewCategory_Label));
		text += ((category == null) ? HttpContext.Current.Request.QueryString["category"] : category.Name);
		pageTitle.Text = SPHttpUtility.HtmlEncode(text);
		pageHeader.Text = SPHttpUtility.HtmlEncode(text);
		Page.Form.DefaultButton = okButton.UniqueID;
	}

	protected override void OnPreRender(EventArgs e)
	{
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.CrawledPropertyCategories);
		helper.OnPreRender();
		ApplyReadOnlyModePolicy();
	}

	private void ApplyReadOnlyModePolicy()
	{
		nameTextBox.Enabled = false;
		mapToContentCheckBox.Enabled = false;
		searchableCheckBox.Enabled = false;
		queryableCheckBox.Enabled = false;
		retrievableCheckBox.Enabled = false;
		deleteUnmappedButton.Enabled = false;
		okButton.Enabled = false;
	}
}
