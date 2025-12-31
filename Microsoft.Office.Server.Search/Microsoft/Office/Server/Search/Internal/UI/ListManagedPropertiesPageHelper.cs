using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal sealed class ListManagedPropertiesPageHelper
{
	private readonly Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage page;

	private readonly Func<string, string> formatUrlDelegate;

	private readonly SearchObjectLevel? level;

	private bool stayOnCurrentPage;

	public ListManagedPropertiesPageHelper(Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage page, Func<string, string> formatUrlDelegate, SearchObjectLevel? level)
	{
		this.page = page;
		this.formatUrlDelegate = formatUrlDelegate;
		this.level = level;
		stayOnCurrentPage = false;
	}

	public void PreviousButtonClicked(object o, EventArgs ea)
	{
		SetTraverseDirection(forward: false);
		DisplayError(string.Empty);
	}

	public void NextButtonClicked(object o, EventArgs ea)
	{
		SetTraverseDirection(forward: true);
		DisplayError(string.Empty);
	}

	public void SearchButtonClicked(object o, EventArgs ea)
	{
		InitializeHiddenControls();
		DisplayError(string.Empty);
	}

	public void OnPreRender(Control control)
	{
		page.ManagedPropertyTextBox.Focus();
		AddScriptToPage(control);
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(page.BtnDefaults.ClientID);
		page.ManagedPropertyTextBox.Attributes.Add("onkeypress", "return EnterPressed(event, '" + text + "')");
		InitializeGridView();
		if (CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft && page.BtnDefaults != null)
		{
			page.BtnDefaults.ImageUrl = page.BtnDefaults.ImageUrl.Replace("icongo01.gif", "icongo01rtl.gif");
		}
	}

	public void InitializeGridView()
	{
		page.ListManagedProperties.AllowSorting = false;
		page.ListManagedProperties.EnableViewState = false;
		page.ListManagedProperties.AllowGrouping = false;
		page.ListManagedProperties.AutoGenerateColumns = false;
		string text = page.ManagedPropertyTextBox.Text;
		bool flag = string.IsNullOrWhiteSpace(page.TraverseDirectionForwardHiddenTextBox.Text) || Convert.ToBoolean(page.TraverseDirectionForwardHiddenTextBox.Text);
		string text2;
		string text3;
		if (stayOnCurrentPage)
		{
			text2 = page.PreviousFirstPropertyNameHiddenTextBox.Text;
			text3 = page.PreviousLastPropertyNameHiddenTextBox.Text;
		}
		else
		{
			text2 = page.FirstPropertyNameHiddenTextBox.Text;
			text3 = page.LastPropertyNameHiddenTextBox.Text;
		}
		ManagedPropertyInfoCollection managedPropertyInfoCollection;
		try
		{
			managedPropertyInfoCollection = page.SchemaMgr.QueryManagedProperties(text, 51, flag ? text3 : text2, flag, 3, useFilterOnAliases: true);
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
		List<ManagedPropertyInfo> list = managedPropertyInfoCollection.OrderBy((ManagedPropertyInfo mp) => mp.Name, StringComparer.Ordinal).ToList();
		DataTable managedPropertiesAsDataTable = GetManagedPropertiesAsDataTable(list.Take(50), formatUrlDelegate);
		page.ListManagedProperties.DataSource = managedPropertiesAsDataTable;
		page.ListManagedProperties.DataBind();
		HighlightImplicitProperties();
		page.ListManagedProperties.DataBoundHasBeenRaised = true;
		int num = managedPropertyInfoCollection.Count();
		if (num > 0)
		{
			page.FirstPropertyNameHiddenTextBox.Text = list[Math.Min(num - 1, 1)].Name;
			page.LastPropertyNameHiddenTextBox.Text = list[Math.Min(num, 50) - 1].Name;
			page.PreviousFirstPropertyNameHiddenTextBox.Text = text2;
			page.PreviousLastPropertyNameHiddenTextBox.Text = text3;
			if (string.IsNullOrWhiteSpace(page.LastPropertyNumberHiddenTextBox.Text))
			{
				page.LastPropertyNumberHiddenTextBox.Text = "0";
			}
			if (string.IsNullOrWhiteSpace(page.FirstPropertyNumberHiddenTextBox.Text))
			{
				page.FirstPropertyNumberHiddenTextBox.Text = "0";
			}
			if (!stayOnCurrentPage)
			{
				if (flag)
				{
					page.FirstPropertyNumberHiddenTextBox.Text = (int.Parse(page.LastPropertyNumberHiddenTextBox.Text) + 1).ToString(CultureInfo.InvariantCulture);
					page.LastPropertyNumberHiddenTextBox.Text = (int.Parse(page.FirstPropertyNumberHiddenTextBox.Text) + managedPropertiesAsDataTable.Rows.Count - 1).ToString(CultureInfo.InvariantCulture);
				}
				else
				{
					page.LastPropertyNumberHiddenTextBox.Text = (int.Parse(page.FirstPropertyNumberHiddenTextBox.Text) - 1).ToString(CultureInfo.InvariantCulture);
					page.FirstPropertyNumberHiddenTextBox.Text = (int.Parse(page.LastPropertyNumberHiddenTextBox.Text) - managedPropertiesAsDataTable.Rows.Count + 1).ToString(CultureInfo.InvariantCulture);
				}
			}
		}
		else
		{
			InitializeHiddenControls();
		}
		bool visiblePreviousButton = true;
		bool visiblePagePropertyRangeLabel = true;
		bool visibleNextButton = true;
		if (Convert.ToInt32(page.FirstPropertyNumberHiddenTextBox.Text) == 1 && num <= 50)
		{
			visiblePreviousButton = false;
			visiblePagePropertyRangeLabel = false;
			visibleNextButton = false;
		}
		else if (Convert.ToInt32(page.FirstPropertyNumberHiddenTextBox.Text) == 1)
		{
			visiblePreviousButton = false;
		}
		else if (num <= 50)
		{
			visibleNextButton = false;
		}
		AdjustControls(visiblePreviousButton, visiblePagePropertyRangeLabel, visibleNextButton);
		page.PagePropertyRangeLabel.Text = page.FirstPropertyNumberHiddenTextBox.Text + "-" + page.LastPropertyNumberHiddenTextBox.Text;
	}

	public void AdjustControls(bool visiblePreviousButton, bool visiblePagePropertyRangeLabel, bool visibleNextButton)
	{
		page.PreviousButton.Visible = visiblePreviousButton;
		page.PagePropertyRangeLabel.Visible = visiblePagePropertyRangeLabel;
		page.NextButton.Visible = visibleNextButton;
	}

	public void InitializeHiddenControls()
	{
		page.FirstPropertyNameHiddenTextBox.Text = string.Empty;
		page.LastPropertyNameHiddenTextBox.Text = string.Empty;
		page.PreviousFirstPropertyNameHiddenTextBox.Text = string.Empty;
		page.PreviousLastPropertyNameHiddenTextBox.Text = string.Empty;
		page.FirstPropertyNumberHiddenTextBox.Text = "0";
		page.LastPropertyNumberHiddenTextBox.Text = "0";
		SetTraverseDirection(forward: true);
	}

	private void SetTraverseDirection(bool forward)
	{
		page.TraverseDirectionForwardHiddenTextBox.Text = (forward ? "true" : "false");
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
		if (text.Equals("editmap", StringComparison.OrdinalIgnoreCase))
		{
			SPRedirectFlags flags = ((level == SearchObjectLevel.Ssa) ? SPRedirectFlags.Static : SPRedirectFlags.RelativeToLayoutsPage);
			string text3 = ((level == SearchObjectLevel.SPSiteSubscription) ? "searchadmin/" : string.Empty);
			SPUtility.Redirect(text3 + formatUrlDelegate("managedproperty.aspx?property=" + SPHttpUtility.UrlKeyValueEncode(text2)), flags, HttpContext.Current);
			return;
		}
		if (text.Equals("delete", StringComparison.OrdinalIgnoreCase))
		{
			ManagedPropertyInfo managedProperty = page.SchemaMgr.GetManagedProperty(text2);
			if (managedProperty.DeleteDisallowed)
			{
				stayOnCurrentPage = true;
				DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Error_DeleteDisallowed_Text));
				return;
			}
			try
			{
				page.SchemaMgr.DeleteManagedProperty(managedProperty);
			}
			catch (SchemaException ex)
			{
				stayOnCurrentPage = true;
				DisplayError(ex.Message);
				return;
			}
			catch (Exception)
			{
				stayOnCurrentPage = true;
				DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_UnknownError));
				return;
			}
		}
		SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public void AddScriptToPage(Control control)
	{
		if (!SPPageContentManager.IsClientScriptBlockRegistered(control.Page, "ManagedPropertyActionHandler.DeletePrompt"))
		{
			string postBackEventReference = control.Page.ClientScript.GetPostBackEventReference(control, "%1");
			string scriptLiteralToEncode = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_DeleteConfirm_Text);
			string script = "\r\n                function PerformAction(arguments)\r\n                {\r\n                    " + postBackEventReference.Replace("'%1'", "arguments") + ";\r\n                }\r\n\r\n                function ConfirmDelete(strArguments)\r\n                {\r\n                    if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'))\r\n                    {\r\n                        " + postBackEventReference.Replace("'%1'", "strArguments") + ";\r\n                    }\r\n                }";
			SPPageContentManager.RegisterClientScriptBlock(control.Page, GetType(), "ManagedPropertyActionHandler.DeletePrompt", script);
			SPPageContentManager.RegisterClientScriptBlock(control.Page, GetType(), "__ENTERPRESSED__", "\r\n                function EnterPressed(e, searchButtonId)\r\n                {\r\n                    var evt = e ? e : window.event;\r\n                    var searchButton = document.getElementById(searchButtonId);\r\n                    if (searchButton)\r\n                    {\r\n                        if (evt.keyCode == 13)\r\n                        {\r\n                            searchButton.click();\r\n                            return false;\r\n                        }\r\n                    }\r\n                }");
		}
	}

	private static DataTable GetManagedPropertiesAsDataTable(IEnumerable<ManagedPropertyInfo> managedProperties, Func<string, string> formatPageUrl)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		DataTable dataTable2 = dataTable;
		dataTable2.Columns.Add(new DataColumn("PropertyName", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("PropertyId", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("PropertyUrl", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Type", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("MultiValued", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Queryable", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Searchable", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Retrievable", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Refinable", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Sortable", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("SafeForAnonymous", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Mappings", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Aliases", typeof(string)));
		dataTable2.Columns.Add(new DataColumn("Implicit", typeof(bool)));
		foreach (ManagedPropertyInfo managedProperty in managedProperties)
		{
			DataRow dataRow = dataTable2.NewRow();
			dataRow["PropertyName"] = managedProperty.Name;
			dataRow["PropertyId"] = managedProperty.Name;
			dataRow["Type"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.ManagedType);
			if (!managedProperty.IsImplicit)
			{
				dataRow["MultiValued"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.HasMultipleValues, "MultiValued");
				dataRow["Queryable"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.Queryable, "Queryable");
				dataRow["Searchable"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.Searchable, "Searchable");
				dataRow["Retrievable"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.Retrievable, "Retrievable");
				dataRow["Refinable"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.Refinable, "Refinable");
				dataRow["Sortable"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.Sortable, "Sortable");
				dataRow["SafeForAnonymous"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(managedProperty.SafeForAnonymous, "SafeForAnonymous");
				dataRow["PropertyUrl"] = formatPageUrl("managedproperty.aspx?property=" + SPHttpUtility.UrlKeyValueEncode(managedProperty.Name));
			}
			dataRow["Implicit"] = managedProperty.IsImplicit;
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = true;
			int num = 0;
			foreach (CrawledPropertyInfo mappedCrawledProperty in managedProperty.MappedCrawledProperties)
			{
				if (flag)
				{
					flag = false;
				}
				else
				{
					stringBuilder.Append(", ");
				}
				if (num >= 3)
				{
					stringBuilder.Append("...");
					break;
				}
				stringBuilder.Append("<a href=\"");
				string value = formatPageUrl("crawledproperty.aspx");
				stringBuilder.Append(value);
				stringBuilder.Append("&" + HttpEncodingUtility.HtmlAttributeEncode(Microsoft.Office.Server.Search.Administration.SchemaUtilities.CreateCrawledPropertyParameters(mappedCrawledProperty)));
				stringBuilder.Append("\">");
				stringBuilder.Append(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(mappedCrawledProperty, displayFullName: false)));
				stringBuilder.Append("</a>");
				num++;
			}
			dataRow["Mappings"] = stringBuilder.ToString();
			stringBuilder = new StringBuilder();
			bool flag2 = true;
			int num2 = 0;
			if (managedProperty.Aliases != null)
			{
				foreach (string alias in managedProperty.Aliases)
				{
					if (flag2)
					{
						flag2 = false;
					}
					else
					{
						stringBuilder.Append(", ");
					}
					if (num2 >= 3)
					{
						stringBuilder.Append("...");
						break;
					}
					stringBuilder.Append(SPHttpUtility.HtmlEncode(alias));
					num2++;
				}
			}
			dataRow["Aliases"] = stringBuilder.ToString();
			dataTable2.Rows.Add(dataRow);
		}
		return dataTable2;
	}

	private void HighlightImplicitProperties()
	{
		if (!(page.ListManagedProperties.DataSource is DataTable dataTable))
		{
			return;
		}
		for (int i = 0; i < page.ListManagedProperties.Rows.Count; i++)
		{
			GridViewRow gridViewRow = page.ListManagedProperties.Rows[i];
			Microsoft.SharePoint.WebControls.Menu menu = (gridViewRow.Cells[0].HasControls() ? (gridViewRow.Cells[0].Controls[0] as Microsoft.SharePoint.WebControls.Menu) : null);
			if (Convert.ToBoolean(dataTable.Rows[i]["Implicit"]))
			{
				gridViewRow.CssClass = ((gridViewRow.RowState == DataControlRowState.Alternate) ? ("ms-implicit-property-row-alternate " + page.ListManagedProperties.AlternatingRowStyle.CssClass) : "ms-implicit-property-row ");
				if (menu != null)
				{
					menu.HiddenMenuItemIds = "deleteMenuItem";
				}
			}
		}
	}

	private void DisplayError(string message)
	{
		page.PageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(message);
	}
}
