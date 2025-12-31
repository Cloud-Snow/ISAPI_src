using System;
using System.Collections.Specialized;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal sealed class CategoryPageHelper
{
	private readonly Microsoft.Office.Server.Search.Internal.UI.ICategoryPage page;

	private readonly Control control;

	private readonly Func<string, string> formatUrlDelegate;

	public CategoryPageHelper(Microsoft.Office.Server.Search.Internal.UI.ICategoryPage page, Control control, Func<string, string> formatUrlDelegate)
	{
		this.page = page;
		this.control = control;
		this.formatUrlDelegate = formatUrlDelegate;
	}

	public void Onload()
	{
		CategoryInfoCollection allCategories;
		try
		{
			allCategories = page.SchemaMgr.GetAllCategories();
		}
		catch (SchemaException ex)
		{
			DisplayError(ex.Message, canRetry: false);
			return;
		}
		catch (Exception)
		{
			DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_UnknownError), canRetry: false);
			return;
		}
		string text = HttpContext.Current.Request.QueryString["category"];
		if (text == null)
		{
			DisplayError(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Category_Error_CategoryNotSpecified_Text), canRetry: false);
			return;
		}
		if (!allCategories.Contains(text))
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.Category_Error_CategoryNotFound_FormatText, text), canRetry: false);
			return;
		}
		page.Category = allCategories[text];
		if (!control.Page.IsPostBack)
		{
			Uri urlReferrer = HttpContext.Current.Request.UrlReferrer;
			if (null != urlReferrer && SPUtility.RedirectValidate(urlReferrer.ToString(), HttpContext.Current))
			{
				page.ParentUrl = urlReferrer.ToString();
			}
			else
			{
				page.ParentUrl = formatUrlDelegate("ListCategories.aspx");
			}
			page.ParentUrlHiddenTextBox.Text = page.ParentUrl;
		}
		else if (SPUtility.RedirectValidate(page.ParentUrlHiddenTextBox.Text, HttpContext.Current))
		{
			page.ParentUrl = page.ParentUrlHiddenTextBox.Text;
		}
		else
		{
			page.ParentUrl = formatUrlDelegate("ListCategories.aspx");
		}
		page.DeleteUnmappedButton.Click += DeleteUnmappedButtonClicked;
		page.OkButton.Click += OkButtonClicked;
	}

	public void OnPreRender()
	{
		if (page.Category != null)
		{
			page.NameTextBox.Text = page.Category.Name;
			page.MapToContentCheckBox.Checked = page.Category.MapToContents;
			page.SearchableCheckBox.Checked = page.Category.FullTextQueriable;
			page.QueryableCheckBox.Checked = page.Category.Queryable;
			page.RetrievableCheckBox.Checked = page.Category.Retrievable;
		}
		CreateClientScript();
		AttachClientScriptToControls();
	}

	public void DisplayError(string message, bool canRetry)
	{
		page.PageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(message);
		if (!canRetry)
		{
			page.NameTextBox.Enabled = false;
			page.MapToContentCheckBox.Enabled = false;
			page.SearchableCheckBox.Enabled = false;
			page.QueryableCheckBox.Enabled = false;
			page.RetrievableCheckBox.Enabled = false;
			page.DeleteUnmappedButton.Enabled = false;
			page.OkButton.Enabled = false;
			page.CancelButton.OnClientClick = "history.back(); return false;";
		}
	}

	public void CreateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                        function Cancel()\r\n                        {\r\n                            window.location = document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(page.ParentUrlHiddenTextBox.ClientID));
		stringBuilder.Append("').value;\r\n                        }");
		SPPageContentManager.RegisterClientScriptBlock(control.Page, GetType(), "__Cancel__", stringBuilder.ToString());
	}

	public void AttachClientScriptToControls()
	{
		page.CancelButton.OnClientClick = "Cancel(); return false;";
	}

	public void DeleteUnmappedButtonClicked(object sender, EventArgs e)
	{
		try
		{
			page.SchemaMgr.DeleteUnmappedProperties(page.Category);
		}
		catch (SchemaException ex)
		{
			DisplayError(ex.Message, canRetry: true);
			return;
		}
		catch (Exception)
		{
			DisplayError(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Category_Error_CouldNotDelete_Text), canRetry: true);
			return;
		}
		page.PageLevelInformation.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_BulkSettings_DeleteUnmapped_OK_Text);
	}

	public void OkButtonClicked(object sender, EventArgs e)
	{
		if (!control.Page.IsValid)
		{
			DisplayError(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ServerAdminValidator_Input_Page_Level_Error), canRetry: true);
			return;
		}
		string name = page.Category.Name;
		try
		{
			page.Category.Name = page.NameTextBox.Text;
			page.Category.MapToContents = page.MapToContentCheckBox.Checked;
			page.Category.FullTextQueriable = page.SearchableCheckBox.Checked;
			page.Category.Retrievable = page.RetrievableCheckBox.Checked;
			page.Category.Queryable = page.QueryableCheckBox.Checked;
			page.SchemaMgr.UpdateCategory(HttpContext.Current.Request.QueryString["category"], page.Category);
		}
		catch (SchemaException ex)
		{
			DisplayError(ex.Message, canRetry: false);
			return;
		}
		catch (Exception ex2)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.Schema_Error_CouldNotSave_FormatText, ex2.Message), canRetry: false);
			return;
		}
		if (!string.Equals(name, page.Category.Name, StringComparison.Ordinal))
		{
			UriBuilder uriBuilder = new UriBuilder(page.ParentUrl);
			NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uriBuilder.Query);
			if (nameValueCollection["category"] != null)
			{
				nameValueCollection["category"] = page.Category.Name;
				string text = "";
				foreach (string item in nameValueCollection)
				{
					if (!string.IsNullOrEmpty(text))
					{
						text += "&";
					}
					text += item;
					text += "=";
					text += nameValueCollection[item];
				}
				uriBuilder.Query = text;
				page.ParentUrl = uriBuilder.Uri.ToString();
			}
		}
		SPUtility.Redirect(page.ParentUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
