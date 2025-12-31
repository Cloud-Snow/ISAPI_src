using System;
using System.Data;
using System.Globalization;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal sealed class ListCategoriesPageHelper
{
	private const string CategoryName = "CategoryName";

	private const string CategoryUrl = "CategoryUrl";

	private const string NumberOfProperties = "NumberOfProperties";

	private const string CategoryScriptName = "CategoryScriptName";

	private readonly Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage page;

	private readonly Func<string, string> formatUrlDelegate;

	private readonly SearchObjectLevel? level;

	private CategoryInfoCollection allCategories;

	public ListCategoriesPageHelper(Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage page, Func<string, string> formatUrlDelegate, SearchObjectLevel? level)
	{
		this.page = page;
		this.formatUrlDelegate = formatUrlDelegate;
		this.level = level;
	}

	public void OnPreRender(Control control)
	{
		InitializeGridView();
		AddScriptToPage(control);
	}

	public void OnLoad()
	{
		try
		{
			allCategories = page.SchemaMgr.GetAllCategories();
		}
		catch (SchemaException ex)
		{
			DisplayError(ex.Message);
		}
		catch (Exception)
		{
			DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_UnknownError));
		}
	}

	public void InitializeGridView()
	{
		page.ListCategoriesProperties.AutoGenerateColumns = false;
		page.ListCategoriesProperties.AllowSorting = false;
		page.ListCategoriesProperties.EnableViewState = false;
		page.ListCategoriesProperties.AllowGrouping = false;
		page.ListCategoriesProperties.PagerSettings.Mode = PagerButtons.Numeric;
		page.ListCategoriesProperties.PagerSettings.PageButtonCount = 10;
		page.ListCategoriesProperties.PageIndexChanging += PageIndexChanging;
		DataTable categoriesAsDataTable = GetCategoriesAsDataTable(allCategories, formatUrlDelegate);
		page.ListCategoriesProperties.DataSource = categoriesAsDataTable;
		page.ListCategoriesProperties.DataBind();
		page.ListCategoriesProperties.DataBoundHasBeenRaised = true;
		if (page.LinksToolBar != null && page.Pager != null)
		{
			page.Pager.Visible = page.ListCategoriesProperties != null && page.ListCategoriesProperties.PageCount > 1;
		}
	}

	private void PageIndexChanging(object sender, GridViewPageEventArgs e)
	{
		page.ListCategoriesProperties.PageIndex = e.NewPageIndex;
		page.ListCategoriesProperties.DataBind();
		page.ListCategoriesProperties.PageIndex = e.NewPageIndex;
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == null)
		{
			return;
		}
		int num = eventArgument.IndexOf(";", StringComparison.OrdinalIgnoreCase);
		if (-1 == num)
		{
			return;
		}
		string text = eventArgument.Substring(0, num);
		string text2 = eventArgument.Substring(num + 1);
		if (text.Equals("editcategory", StringComparison.OrdinalIgnoreCase))
		{
			SPRedirectFlags flags = ((level == SearchObjectLevel.Ssa) ? SPRedirectFlags.Static : SPRedirectFlags.RelativeToLayoutsPage);
			string text3 = ((level == SearchObjectLevel.SPSiteSubscription) ? "searchadmin/" : string.Empty);
			SPUtility.Redirect(text3 + formatUrlDelegate("category.aspx?category=" + SPHttpUtility.UrlKeyValueEncode(text2)), flags, HttpContext.Current);
			return;
		}
		if (text.Equals("delete", StringComparison.OrdinalIgnoreCase) && allCategories.Contains(text2))
		{
			try
			{
				page.SchemaMgr.DeleteCategory(allCategories[text2]);
			}
			catch (SchemaException ex)
			{
				DisplayError(ex.Message);
				return;
			}
			catch (Exception)
			{
				DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_UnknownError));
				return;
			}
		}
		SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public void AddScriptToPage(Control control)
	{
		if (!SPPageContentManager.IsClientScriptBlockRegistered(control.Page, "CategoryActionHandler.DeletePrompt"))
		{
			string postBackEventReference = control.Page.ClientScript.GetPostBackEventReference(control, "%1");
			string scriptLiteralToEncode = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Category_DeleteConfirm_Text);
			string script = "\r\n                function PerformAction(arguments)\r\n                {\r\n                    " + postBackEventReference.Replace("'%1'", "arguments") + ";\r\n                }\r\n\r\n                function ConfirmDelete(strArguments)\r\n                {\r\n                    if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'))\r\n                    {\r\n                        " + postBackEventReference.Replace("'%1'", "strArguments") + ";\r\n                     }\r\n                }";
			SPPageContentManager.RegisterClientScriptBlock(control.Page, GetType(), "CategoryActionHandler.DeletePrompt", script);
		}
	}

	internal static DataTable GetCategoriesAsDataTable(CategoryInfoCollection categories, Func<string, string> formatPageUrl)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		DataTable dataTable2 = dataTable;
		dataTable2.Columns.Add(new DataColumn("CategoryName", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("CategoryUrl", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("NumberOfProperties", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("CategoryScriptName", typeof(string)));
		foreach (CategoryInfo category in categories)
		{
			DataRow dataRow = dataTable2.NewRow();
			dataRow["CategoryName"] = category.Name;
			dataRow["CategoryScriptName"] = SPHttpUtility.EcmaScriptStringLiteralEncode(category.Name);
			dataRow["NumberOfProperties"] = category.CrawledPropertyCount.ToString(CultureInfo.InvariantCulture);
			dataRow["CategoryUrl"] = formatPageUrl("ListCrawledProperties.aspx?category=" + SPHttpUtility.UrlKeyValueEncode(category.Name));
			dataTable2.Rows.Add(dataRow);
		}
		return dataTable2;
	}

	private void DisplayError(string message)
	{
		page.PageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(message);
	}
}
