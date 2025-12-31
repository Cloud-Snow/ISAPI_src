using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.Topology;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DashboardPage : Microsoft.SharePoint.WebPartPages.WebPartPage
{
	public enum DashboardLayout
	{
		ThreeColumnHorizontal,
		OneColumnVertical,
		TwoColumnVertical
	}

	public enum KpiListCreation
	{
		CreateNew,
		SelectExistingLater,
		DoNotCreate
	}

	protected HtmlContainerControl filterZoneLeftNavDiv;

	internal static readonly SPContentTypeId DashboardContentTypeId = new SPContentTypeId("0x010100A2E3C117A0C5482fAEE3D57C48CB042F");

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPWebPartManager sPWebPartManager = WebPartManager.GetCurrentWebPartManager(this) as SPWebPartManager;
		if (!(sPWebPartManager.Zones["FilterZone"] is Microsoft.SharePoint.WebPartPages.WebPartZone webPartZone) || filterZoneLeftNavDiv == null)
		{
			return;
		}
		bool flag = true;
		if (!PageUtility.IsPageCurrentlyInSomeEditMode(this))
		{
			flag = false;
			if (webPartZone.WebParts != null)
			{
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart3 in webPartZone.WebParts)
				{
					if (!(webPart3 is ApplyFiltersWebPart) && !(webPart3 is ContextFilterWebPart) && !(webPart3 is IApplyAbleFilter))
					{
						flag = true;
						break;
					}
				}
			}
			if (!flag && sPWebPartManager.WebParts != null)
			{
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart4 in sPWebPartManager.WebParts)
				{
					if (webPart4 is IApplyAbleFilter { FilterConfigured: not false })
					{
						flag = true;
						break;
					}
				}
			}
		}
		filterZoneLeftNavDiv.Visible = flag;
	}

	internal static SPFile CreateDashboard(DashboardLayout layout, string fileName, string folderUrl, int? navNodeId, string title, string description, SPList reportDocLib, KpiListCreation kpiListCreation, out string newKpiListUrl)
	{
		newKpiListUrl = null;
		SPWeb parentWeb = reportDocLib.ParentWeb;
		string dashboardTemplatePath = GetDashboardTemplatePath(layout);
		byte[] file = null;
		using (FileStream fileStream = new FileStream(dashboardTemplatePath, FileMode.Open, FileAccess.Read))
		{
			BinaryReader binaryReader = new BinaryReader(fileStream);
			file = binaryReader.ReadBytes(checked((int)fileStream.Length));
		}
		SPFolder sPFolder = ((!string.IsNullOrEmpty(folderUrl)) ? parentWeb.GetFolder(folderUrl) : reportDocLib.RootFolder);
		SPContentTypeId id = reportDocLib.ContentTypes.BestMatch(DashboardContentTypeId);
		string name = reportDocLib.ContentTypes[id].Name;
		string value = id.ToString();
		SPFile sPFile = sPFolder.Files.Add(fileName + ".aspx", file);
		sPFile.Item["ContentType"] = name;
		sPFile.Item["ContentTypeId"] = value;
		sPFile.Item[new Guid("2A16B911-B094-46e6-A7CD-227EEA3EFFDB")] = description;
		if (string.IsNullOrEmpty(title))
		{
			int num = fileName.LastIndexOf('.');
			title = ((num <= 0) ? fileName : fileName.Substring(0, num));
		}
		sPFile.Item[new Guid("FA564E0F-0C70-4AB9-B863-0177E6DDD247")] = title;
		sPFile.Item.Update();
		try
		{
			if (navNodeId.HasValue)
			{
				SPNavigationNode navNodeById = GetNavNodeById(parentWeb.Navigation.QuickLaunch, navNodeId.Value);
				string name2 = (string.IsNullOrEmpty(title) ? sPFile.Name : title);
				SPNavigationSiteMapNode.CreateSPNavigationNode(name2, sPFile.Url, NodeTypes.AuthoredLinkPlain, navNodeById.Children);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(947352372u, ULSCat.msoulscat_SPS_BusinessData, ex, string.Format(CultureInfo.InvariantCulture, "Failed to add the newly-created dashboard {0} to the QuickLaunch.", new object[1] { sPFile.Name }));
		}
		if (sPFile.CheckOutType == SPFile.SPCheckOutType.None)
		{
			sPFile.CheckOut();
		}
		if (kpiListCreation == KpiListCreation.CreateNew && parentWeb.DoesUserHavePermissions(SPBasePermissions.ManageLists))
		{
			try
			{
				string uniqueKpiListName = GetUniqueKpiListName(parentWeb, fileName);
				Guid uniqueID = parentWeb.Lists.Add(uniqueKpiListName, string.Format(parentWeb.Locale, StringResourceManager.GetStringWithCultureInfo(LocStringId.SiteAdminCreateDashboard_DefaultKPIListDescription_Text, parentWeb.Locale), new object[1] { fileName }), null, "065C78BE-5231-477e-A972-14177CC5B3C7", 432, null);
				newKpiListUrl = parentWeb.Lists[uniqueID].DefaultViewUrl;
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(947352373u, ULSCat.msoulscat_SPS_BusinessData, ex2, "Error adding KPI list and binding it to the webpart.  KPI List {0}", fileName);
				throw;
			}
		}
		return sPFile;
	}

	private static SPNavigationNode GetNavNodeById(SPNavigationNodeCollection nodeCollection, int id)
	{
		SPNavigationNode result = null;
		foreach (SPNavigationNode item in nodeCollection)
		{
			if (item.Id == id)
			{
				result = item;
				break;
			}
		}
		return result;
	}

	private static string GetUniqueKpiListName(SPWeb web, string dashboardName)
	{
		string text = string.Format(web.Locale, StringResourceManager.GetStringWithCultureInfo(LocStringId.KpiListDefaultNameFormat, web.Locale), new object[1] { dashboardName });
		string text2 = text;
		string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo(LocStringId.SiteAdminCreateDashboard_UniqueDashboardNameFormat, web.Locale);
		int num = 1;
		while (ListExists(web, text2))
		{
			text2 = string.Format(web.Locale, stringWithCultureInfo, new object[2] { text, num });
			num = checked(num + 1);
		}
		return text2;
	}

	private static bool ListExists(SPWeb web, string listName)
	{
		bool result = false;
		try
		{
			_ = web.Lists[listName];
			result = true;
		}
		catch (ArgumentException)
		{
		}
		return result;
	}

	private static string GetDashboardTemplatePath(DashboardLayout layout)
	{
		string text = TopologyManager.TemplatePath + "Features\\BizAppsCTypes\\";
		return layout switch
		{
			DashboardLayout.OneColumnVertical => text + "DashboardTemplate1CV.aspx", 
			DashboardLayout.TwoColumnVertical => text + "DashboardTemplate2CV.aspx", 
			_ => text + "DashboardTemplateH.aspx", 
		};
	}

	public static string GetRelatedLinksZone(DashboardLayout layout)
	{
		string empty = string.Empty;
		return layout switch
		{
			DashboardLayout.ThreeColumnHorizontal => "MiddleMiddleZone", 
			DashboardLayout.OneColumnVertical => string.Empty, 
			_ => "MiddleRightZone", 
		};
	}

	public static string GetEwr1Zone(DashboardLayout layout)
	{
		string empty = string.Empty;
		return layout switch
		{
			DashboardLayout.ThreeColumnHorizontal => "BottomLeftZone", 
			DashboardLayout.OneColumnVertical => "BottomZone", 
			_ => "BottomLeftZone", 
		};
	}

	public static string GetEwr2Zone(DashboardLayout layout)
	{
		string empty = string.Empty;
		return layout switch
		{
			DashboardLayout.ThreeColumnHorizontal => "BottomMiddleZone", 
			DashboardLayout.OneColumnVertical => string.Empty, 
			_ => "BottomRightZone", 
		};
	}

	public static string GetKpiZone(DashboardLayout layout)
	{
		string empty = string.Empty;
		return layout switch
		{
			DashboardLayout.ThreeColumnHorizontal => "MiddleLeftZone", 
			DashboardLayout.OneColumnVertical => "BottomZone", 
			_ => "MiddleLeftZone", 
		};
	}
}
