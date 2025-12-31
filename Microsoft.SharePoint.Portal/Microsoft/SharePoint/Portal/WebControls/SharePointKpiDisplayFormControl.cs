using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SharePointKpiDisplayFormControl : KpiDisplayFormControlBase
{
	protected PlaceHolder ListViewWebPartPlaceHolder;

	protected override void CreateChildControls()
	{
		SPListItem listItem = SPContext.Current.ListItem;
		checked
		{
			if (listItem != null)
			{
				try
				{
					SharePointKpi sharePointKpi = (SharePointKpi)KpiFactory.GetKpi(listItem);
					using SPSite sPSite = new SPSite(KPIHelper.GetAsAbsoluteUrl(SPHttpUtility.UrlPathDecode(sharePointKpi.DataSource, allowHashParameter: false)));
					using SPWeb sPWeb = sPSite.OpenWeb();
					SPList sPList = null;
					bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
					try
					{
						SPSecurity.CatchAccessDeniedException = false;
						sPList = sPWeb.GetList(sharePointKpi.DataSource);
					}
					catch
					{
						throw new FileNotFoundException();
					}
					finally
					{
						SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
					}
					SPView sPView = null;
					try
					{
						sPView = sPList.Views[sharePointKpi.ListViewGuid];
					}
					catch (ArgumentException)
					{
						sPView = sPList.Views[sharePointKpi.ListViewName];
					}
					string text = "<OrderBy><FieldRef Name=\"Order\"/></OrderBy>";
					string text2 = string.Empty;
					string title = sPList.Title;
					if (sPView.Scope != SPViewScope.Recursive)
					{
						SPFolder folderFromURL = KPIHelper.GetFolderFromURL(sharePointKpi.DataSource);
						if (folderFromURL != null)
						{
							title = folderFromURL.ServerRelativeUrl;
							if (title[0] == '/')
							{
								title = title.Substring(1, title.Length - 1);
							}
							text2 = "<Where><Eq><FieldRef Name=\"FileDirRef\"/><Value Type=\"Text\">" + title + "</Value></Eq></Where>";
							sPView.Scope = SPViewScope.Recursive;
						}
					}
					if (sPList.ServerTemplateCanCreateFolders)
					{
						text2 = KPIHelper.CombineIgnoreFolders(sPList, text2);
					}
					if (!string.IsNullOrEmpty(sPView.Query))
					{
						int num = sPView.Query.IndexOf("<Where>", StringComparison.Ordinal);
						int num2 = sPView.Query.IndexOf("</Where>", StringComparison.Ordinal);
						if (num >= 0 && num2 >= 0)
						{
							string query = sPView.Query.Substring(num + 7, num2 - num - 7);
							text2 = "<Where>" + KPIHelper.CombineItems(query, StripWhereClause(text2), "And") + "</Where>";
						}
					}
					text += text2;
					sPView.Query = text;
					SPViewFieldCollection viewFields = sPView.ViewFields;
					bool flag = false;
					if (viewFields.Exists("LinkTitle"))
					{
						viewFields.Delete("LinkTitle");
						flag = true;
					}
					if (viewFields.Exists("LinkTitleNoMenu"))
					{
						viewFields.Delete("LinkTitleNoMenu");
						flag = true;
					}
					if (flag && !viewFields.Exists("Title"))
					{
						viewFields.Add("Title");
					}
					string text3 = sPView.SchemaXml;
					if (sPView.TabularView)
					{
						XmlDocument xmlDocument = new XmlDocument();
						using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text3)))
						{
							xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
							xmlDocument.Load(xmlTextReader);
						}
						XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("TabularView");
						xmlAttribute.Value = "false";
						xmlDocument.ChildNodes[0].Attributes.Append(xmlAttribute);
						text3 = xmlDocument.InnerXml;
					}
					XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
					xsltListViewWebPart.AllowEdit = false;
					xsltListViewWebPart.ID = ClientID + "_LVWP";
					xsltListViewWebPart.ViewFlag = "1";
					xsltListViewWebPart.WebId = sPWeb.ID;
					xsltListViewWebPart.XmlDefinition = text3;
					xsltListViewWebPart.ListName = sPList.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
					xsltListViewWebPart.ChromeType = PartChromeType.None;
					xsltListViewWebPart.Description = sPList.Description;
					xsltListViewWebPart.CatalogIconImageUrl = sPList.ImageUrl;
					ListViewWebPartPlaceHolder.Controls.Add(xsltListViewWebPart);
				}
				catch (FileNotFoundException)
				{
				}
				catch (ArgumentException)
				{
				}
			}
			base.CreateChildControls();
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		EnsureChildControls();
		base.Render(writer);
	}

	private static string StripWhereClause(string query)
	{
		string result = string.Empty;
		if (!string.IsNullOrEmpty(query))
		{
			int num = query.IndexOf("<Where>", StringComparison.Ordinal);
			int num2 = query.IndexOf("</Where>", StringComparison.Ordinal);
			if (num >= 0 && num2 >= 0)
			{
				result = checked(query.Substring(num + 7, num2 - num - 7));
			}
		}
		return result;
	}
}
