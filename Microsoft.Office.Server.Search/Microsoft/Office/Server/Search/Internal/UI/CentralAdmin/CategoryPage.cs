using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CategoryPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.ICategoryPage
{
	protected TextBox parentUrlHiddenTextBox;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox nameTextBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox mapToContentCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox searchableCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox queryableCheckBox;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox retrievableCheckBox;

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

	Microsoft.SharePoint.WebControls.InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.NameTextBox => nameTextBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.MapToContentCheckBox => mapToContentCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.SearchableCheckBox => searchableCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.QueryableCheckBox => queryableCheckBox;

	Microsoft.SharePoint.WebControls.InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.ICategoryPage.RetrievableCheckBox => retrievableCheckBox;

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
		helper = new Microsoft.Office.Server.Search.Internal.UI.CategoryPageHelper(this, this, base.FormatPageUrlWithSSAId);
		helper.Onload();
		string text = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Category_PageTitleBase_Text), new object[1] { base.CurrentSearchApplication.Name });
		text += ((category == null) ? HttpContext.Current.Request.QueryString["category"] : category.Name);
		pageTitle.Text = SPHttpUtility.HtmlEncode(text);
		pageHeader.Text = SPHttpUtility.HtmlEncode(text);
		Page.Form.DefaultButton = okButton.UniqueID;
	}

	protected override void OnPreRender(EventArgs e)
	{
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.CrawledPropertyCategories);
		helper.OnPreRender();
	}
}
