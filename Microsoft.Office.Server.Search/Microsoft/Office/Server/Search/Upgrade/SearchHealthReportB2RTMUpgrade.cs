using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.6.0")]
internal class SearchHealthReportB2RTMUpgrade : Microsoft.Office.Server.Search.Upgrade.SiteAction
{
	private static HashSet<string> ReportFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "CrawlProcessingPerActivity.aspx", "CrawlProcessingPerComponent.aspx", "CrawlQueue.aspx", "CrawlRatePerContentSource.aspx", "CrawlRatePerType.aspx", "QueryLatency.aspx", "QueryLatencyTrend.aspx", "SharePointBackendQueryLatency.aspx" };

	public override string Description => "Beta2 -> RTM AdminReports library upgrade";

	public override void Upgrade()
	{
		base.Log.InfoTag(2474388u, "Enter: SearchHealthReportB2RTMUpgrade:Upgrade()");
		base.Log.InfoTag(2474389u, "SearchHealthReportB2RTMUpgrade: get site");
		SPSite site = base.Site;
		if (site != null && site.WebApplication.IsAdministrationWebApplication)
		{
			base.Log.InfoTag(2474390u, "SearchHealthReportB2RTMUpgrade: get root web");
			SPWeb rootWeb = site.RootWeb;
			if (rootWeb != null && rootWeb.WebTemplate != null && rootWeb.WebTemplate.Equals("CENTRALADMIN", StringComparison.OrdinalIgnoreCase))
			{
				base.Log.InfoTag(2474391u, "SearchHealthReportB2RTMUpgrade: try to get AdminReports list");
				SPList sPList = null;
				try
				{
					sPList = rootWeb.GetList("AdminReports");
				}
				catch (FileNotFoundException)
				{
					base.Log.InfoTag(2474392u, "SearchHealthReportB2RTMUpgrade: AdminReports list not found");
				}
				catch (Exception ex2)
				{
					base.Log.InfoTag(2474393u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: exception while getting AdminReports list: {0}: {1}", new object[2]
					{
						ex2.GetType().ToString(),
						ex2.Message
					}));
					if (ex2.InnerException != null)
					{
						base.Log.InfoTag(2474394u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: inner exception while getting AdminReports list: {0}: {1}", new object[2]
						{
							ex2.InnerException.GetType().ToString(),
							ex2.InnerException.Message
						}));
					}
					base.Log.InfoTag(2474395u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: skip upgrading this site"));
					throw;
				}
				if (sPList != null)
				{
					base.Log.InfoTag(2474396u, "SearchHealthReportB2RTMUpgrade: got AdminReports list");
					SPFolder rootFolder = sPList.RootFolder;
					if (rootFolder == null)
					{
						base.Log.InfoTag(2474397u, "SearchHealthReportB2RTMUpgrade: no root folder, exit");
						return;
					}
					SPFolderCollection subFolders = rootFolder.SubFolders;
					if (subFolders == null)
					{
						base.Log.InfoTag(2474398u, "SearchHealthReportB2RTMUpgrade: no subfolders, exit");
						return;
					}
					string b = "AdminReports/" + SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,HealthReportSearchLibraryName;", null, rootWeb.Language);
					foreach (SPFolder item in subFolders)
					{
						if (string.Equals(item.Url, b, StringComparison.OrdinalIgnoreCase))
						{
							RemoveReports(item);
							break;
						}
					}
				}
				Guid featureId = new Guid("E792E296-5D7F-47c7-9DFA-52EAE2104C3B");
				SPFeature sPFeature = site.Features[featureId];
				if (sPFeature != null)
				{
					base.Log.InfoTag(2474399u, "SearchHealthReportB2RTMUpgrade: delete OSearchHealthReports feature");
					site.Features.Remove(featureId, force: true);
				}
				if (sPList != null)
				{
					base.Log.InfoTag(2474400u, "SearchHealthReportB2RTMUpgrade: [re-]create OSearchHealthReports feature");
					site.Features.Add(featureId, force: true);
				}
			}
			else
			{
				base.Log.InfoTag(2474401u, "SearchHealthReportB2RTMUpgrade: not CENTRALADMIN-based site. Skip it");
			}
		}
		base.Log.InfoTag(2474402u, "Exit: SearchHealthReportB2RTMUpgrade:Upgrade()");
	}

	private bool RemoveReports(SPFolder folder)
	{
		bool flag = false;
		for (int num = folder.Files.Count - 1; num >= 0; num--)
		{
			SPFile sPFile = folder.Files[num];
			if (ReportFiles.Contains(sPFile.Name))
			{
				base.Log.InfoTag(2474403u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: Found health report: {0} in folder {1}.", new object[2] { sPFile.Name, folder.Name }));
				bool flag2 = false;
				try
				{
					sPFile.Delete();
				}
				catch (Exception ex)
				{
					base.Log.InfoTag(2474432u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: Failed to delete file {0}: {1}.", new object[2] { sPFile.Name, ex.Message }));
					flag2 = true;
				}
				if (!flag2)
				{
					base.Log.InfoTag(2474433u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: File {0} deleted.", new object[1] { sPFile.Name }));
					flag = true;
				}
			}
		}
		if (flag)
		{
			folder.Update();
		}
		for (int num2 = folder.SubFolders.Count - 1; num2 >= 0; num2--)
		{
			if (!RemoveReports(folder.SubFolders[num2]))
			{
				continue;
			}
			if (folder.SubFolders[num2].Files.Count == 0 && folder.SubFolders[num2].SubFolders.Count == 0)
			{
				base.Log.InfoTag(2474434u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: Delete empty folder {0}.", new object[1] { folder.SubFolders[num2].Name }));
				bool flag3 = false;
				string name = folder.SubFolders[num2].Name;
				try
				{
					folder.SubFolders[num2].Delete();
				}
				catch (Exception ex2)
				{
					base.Log.InfoTag(2474435u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: Failed to delete folder {0}: {1}.", new object[2] { name, ex2.Message }));
					flag3 = true;
				}
				if (flag3)
				{
					continue;
				}
				base.Log.InfoTag(2474436u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportB2RTMUpgrade: Folder {0} is deleted.", new object[1] { name }));
				folder.Update();
			}
			flag = true;
		}
		return flag;
	}
}
