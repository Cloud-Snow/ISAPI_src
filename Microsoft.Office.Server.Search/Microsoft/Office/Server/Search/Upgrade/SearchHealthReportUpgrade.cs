using System;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.5.0")]
internal class SearchHealthReportUpgrade : Microsoft.Office.Server.Search.Upgrade.SiteAction
{
	public override string Description => "AdminReports library recreation";

	public override void Upgrade()
	{
		base.Log.InfoTag(2474372u, "Enter: SearchHealthReportUpgrade:Upgrade()");
		base.Log.InfoTag(2474373u, "SearchHealthReportUpgrade: get site");
		SPSite site = base.Site;
		if (site != null && site.WebApplication.IsAdministrationWebApplication)
		{
			base.Log.InfoTag(2474374u, "SearchHealthReportUpgrade: get root web");
			SPWeb rootWeb = site.RootWeb;
			if (rootWeb != null && rootWeb.WebTemplate.Equals("CENTRALADMIN", StringComparison.OrdinalIgnoreCase))
			{
				base.Log.InfoTag(2474375u, "SearchHealthReportUpgrade: try to get AdminReports list");
				SPList sPList = null;
				try
				{
					sPList = rootWeb.GetList("AdminReports");
				}
				catch (FileNotFoundException)
				{
					base.Log.InfoTag(2474376u, "SearchHealthReportUpgrade: AdminReports list not found");
				}
				catch (Exception ex2)
				{
					base.Log.InfoTag(2474377u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportUpgrade: exception while getting AdminReports list: {0}: {1}", new object[2]
					{
						ex2.GetType().ToString(),
						ex2.Message
					}));
					if (ex2.InnerException != null)
					{
						base.Log.InfoTag(2474378u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportUpgrade: inner exception while getting AdminReports list: {0}: {1}", new object[2]
						{
							ex2.InnerException.GetType().ToString(),
							ex2.InnerException.Message
						}));
					}
					base.Log.InfoTag(2474379u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportUpgrade: skip upgrading this site"));
					throw;
				}
				if (sPList != null)
				{
					base.Log.InfoTag(2474380u, "SearchHealthReportUpgrade: got AdminReports list");
					SPFolder rootFolder = sPList.RootFolder;
					SPFolderCollection subFolders = rootFolder.SubFolders;
					string text = "AdminReports/Search";
					foreach (SPFolder item in subFolders)
					{
						if (string.Equals(item.Url, text, StringComparison.OrdinalIgnoreCase))
						{
							string text2 = "AdminReports/" + SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,HealthReportSearchLibraryName;", null, rootWeb.Language);
							if (!string.Equals(text, text2, StringComparison.OrdinalIgnoreCase))
							{
								item.MoveTo(text2);
								base.Log.InfoTag(2474381u, "SearchHealthReportUpgrade: reports are moved to the folder '{0}'", text2);
							}
							DeleteFileInFolder(item, "CrawlProcessingPerActivity.aspx");
							DeleteFileInFolder(item, "CrawlProcessingPerComponent.aspx");
							DeleteFileInFolder(item, "CrawlQueue.aspx");
							DeleteFileInFolder(item, "CrawlRatePerContentSource.aspx");
							DeleteFileInFolder(item, "CrawlRatePerType.aspx");
							DeleteFileInFolder(item, "CrawlStageTimePerItem.aspx");
							DeleteFileInFolder(item, "QueryLatency.aspx");
							DeleteFileInFolder(item, "QueryLatencyTrend.aspx");
							DeleteFileInFolder(item, "SharePointBackendQueryLatency.aspx");
							break;
						}
					}
				}
				Guid featureId = new Guid("E792E296-5D7F-47c7-9DFA-52EAE2104C3B");
				SPFeature sPFeature = site.Features[featureId];
				if (sPFeature != null)
				{
					base.Log.InfoTag(2474382u, "SearchHealthReportUpgrade: delete OSearchHealthReports feature");
					site.Features.Remove(featureId, force: true);
				}
				if (sPList != null)
				{
					base.Log.InfoTag(2474383u, "SearchHealthReportUpgrade: [re-]create OSearchHealthReports feature");
					site.Features.Add(featureId, force: true);
				}
			}
			else
			{
				base.Log.InfoTag(2474384u, "SearchHealthReportUpgrade: not CENTRALADMIN-based site. Skip it");
			}
		}
		base.Log.InfoTag(2474385u, "Exit: SearchHealthReportUpgrade:Upgrade()");
	}

	private void DeleteFileInFolder(SPFolder reportFolder, string filename)
	{
		SPFile sPFile = null;
		try
		{
			sPFile = ContentIterator.GetFileInFolder(reportFolder, filename);
		}
		catch (ArgumentOutOfRangeException)
		{
			base.Log.InfoTag(2474386u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportUpgrade: File {0} not found.", new object[1] { filename }));
			return;
		}
		if (sPFile != null)
		{
			sPFile.Delete();
			base.Log.InfoTag(2474387u, string.Format(CultureInfo.InvariantCulture, "SearchHealthReportUpgrade: File {0} deleted.", new object[1] { filename }));
		}
	}
}
