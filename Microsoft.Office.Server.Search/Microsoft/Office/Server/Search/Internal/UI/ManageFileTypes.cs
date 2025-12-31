using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageFileTypes : SearchApplicationAdminPageBase, IPostBackEventHandler
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected LabelLoc fileTypeHelpText;

	protected Microsoft.SharePoint.WebControls.ToolBarButton createToolbarButton;

	protected SPGridView gridView;

	protected MenuItemTemplate deleteMenuItemTemplate;

	protected static Dictionary<string, string> iconPaths;

	public ManageFileTypes()
	{
		if (iconPaths == null)
		{
			CacheIconPaths();
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
		createToolbarButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_AddExtension_Label);
		createToolbarButton.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_AddExtension_Label);
		createToolbarButton.NavigateUrl = FormatPageUrlWithSSAId("addfiletype.aspx");
		deleteMenuItemTemplate.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageCrawlRules_DeleteMenuItem_Label);
		RegisterScripts();
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(GetCurrentSearchApplication(cached: false));
		if (content.ExtensionList.IsInclusionList)
		{
			fileTypeHelpText.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_InclusionListPageHelp_Text);
		}
		else
		{
			fileTypeHelpText.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_ExclusionListPageHelp_Text);
		}
		List<string> list = new List<string>();
		foreach (Extension extension in content.ExtensionList)
		{
			list.Add(extension.FileExtension);
		}
		string[] array = list.ToArray();
		Array.Sort(array);
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn("Extension"));
		dataTable.Columns.Add(new DataColumn("Icon"));
		dataTable.Columns.Add(new DataColumn("DeleteExt"));
		string[] array2 = array;
		foreach (string text2 in array2)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Extension"] = text2;
			dataRow["Icon"] = GenerateIconHtml(text2);
			dataRow["DeleteExt"] = "ConfirmDelete('delete;" + SPHttpUtility.EcmaScriptStringLiteralEncode(text2) + "')";
			dataTable.Rows.Add(dataRow);
		}
		gridView.DataSource = dataTable;
		gridView.DataBind();
	}

	void IPostBackEventHandler.RaisePostBackEvent(string argsString)
	{
		if (!string.IsNullOrEmpty(argsString))
		{
			int num = argsString.IndexOf(';');
			if (num != -1)
			{
				string text = argsString.Substring(0, num);
				string text2 = argsString.Substring(num + 1);
				string text3;
				if (!string.IsNullOrEmpty(text2) && (text3 = text) != null && text3 == "delete")
				{
					Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(GetCurrentSearchApplication(cached: false));
					Extension extension = content.ExtensionList[text2];
					extension.Delete();
				}
			}
		}
		SPUtility.Redirect(FormatPageUrlWithSSAId("ManageFileTypes.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}

	private void RegisterScripts()
	{
		string value = SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageFileTypes_DeletePrompt_Label));
		string postBackEventReference = base.ClientScript.GetPostBackEventReference(this, "%1");
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function ConfirmDelete(params)\r\n                    {\r\n                        if(confirm('");
		stringBuilder.Append(value);
		stringBuilder.Append("'))\r\n                        {\r\n                            ");
		stringBuilder.Append(postBackEventReference.Replace("'%1'", "params"));
		stringBuilder.Append(";\r\n                        }\r\n                    }\r\n                </script>\r\n            ");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__ManageFileTypesScripts__", stringBuilder.ToString());
	}

	protected static string GenerateIconHtml(string extension)
	{
		string empty = string.Empty;
		empty = ((!iconPaths.ContainsKey(extension) || iconPaths[extension] == null) ? "/_layouts/15/images/unknow16.gif" : ("/_layouts/15/images/" + iconPaths[extension]));
		string text = HttpEncodingUtility.HtmlAttributeEncode(extension);
		return "<img src=\"" + empty + "\" alt=\"" + text + "\" title=\"" + text + "\">";
	}

	private static void CacheIconPaths()
	{
		try
		{
			iconPaths = new Dictionary<string, string>(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
			string path = SPUtility.GetVersionedGenericSetupPath("template\\xml", SPUtility.ContextCompatibilityLevel) + "\\docicon.xml";
			string s = new StreamReader(path).ReadToEnd();
			XmlReader xmlReader = XmlReader.Create(new StringReader(s));
			bool flag = false;
			while (xmlReader.Read())
			{
				if (string.Compare(xmlReader.LocalName, "ByExtension", StringComparison.OrdinalIgnoreCase) == 0)
				{
					flag = !flag;
				}
				else if (string.Compare(xmlReader.LocalName, "Mapping", StringComparison.OrdinalIgnoreCase) == 0 && flag)
				{
					string text = string.Empty;
					string value = string.Empty;
					if (xmlReader.MoveToAttribute("Key"))
					{
						text = xmlReader.Value;
					}
					if (xmlReader.MoveToAttribute("Value"))
					{
						value = xmlReader.Value;
					}
					if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(value))
					{
						iconPaths.Add(text, value);
					}
				}
			}
		}
		catch
		{
		}
	}
}
