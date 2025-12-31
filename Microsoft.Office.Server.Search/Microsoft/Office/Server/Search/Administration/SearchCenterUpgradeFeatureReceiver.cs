using System;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchCenterUpgradeFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1372682u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Activating SearchCenterUpgrade feature...");
		try
		{
			if (properties == null)
			{
				return;
			}
			SPFeature feature = properties.Feature;
			if (feature == null || !(feature.Parent is SPWeb sPWeb))
			{
				return;
			}
			Guid fieldId = new Guid("{A1C08CD7-CA3E-42bd-9CBC-E45BAEAED17F}");
			foreach (SPList list in sPWeb.Lists)
			{
				if (list == null || list.BaseTemplate != SPListTemplateType.Posts)
				{
					continue;
				}
				ULS.SendTraceTag(1372683u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found tabs list '{0}'", list.RootFolder.ServerRelativeUrl);
				foreach (SPListItem item in list.Items)
				{
					if (item != null)
					{
						string strA = null;
						try
						{
							strA = item[fieldId] as string;
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1372684u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Getting page field failed: {0}", ex);
						}
						if (string.Compare(strA, "default.aspx", StringComparison.OrdinalIgnoreCase) == 0)
						{
							item[fieldId] = "14/default.aspx";
							ULS.SendTraceTag(1372685u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Changing page to '{0}'...", item[fieldId]);
							item.Update();
						}
						else if (string.Compare(strA, "advanced.aspx", StringComparison.OrdinalIgnoreCase) == 0)
						{
							item[fieldId] = "14/advanced.aspx";
							ULS.SendTraceTag(1372686u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Changing page to '{0}'...", item[fieldId]);
							item.Update();
						}
						else if (string.Compare(strA, "results.aspx", StringComparison.OrdinalIgnoreCase) == 0)
						{
							item[fieldId] = "14/results.aspx";
							ULS.SendTraceTag(1372687u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Changing page to '{0}'...", item[fieldId]);
							item.Update();
						}
						else if (string.Compare(strA, "peopleresults.aspx", StringComparison.OrdinalIgnoreCase) == 0)
						{
							item[fieldId] = "14/peopleresults.aspx";
							ULS.SendTraceTag(1372688u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Changing page to '{0}'...", item[fieldId]);
							item.Update();
						}
					}
				}
			}
			SPEventReceiverDefinition sPEventReceiverDefinition = null;
			try
			{
				using (SPWeb sPWeb2 = sPWeb.Site.OpenWeb(sPWeb.ID))
				{
					sPEventReceiverDefinition = Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureRemoved(typeof(PublishingWebEventReceiver), SPEventReceiverType.ItemDeleting, sPWeb2.EventReceivers);
				}
				string pagesListName = PageUtility.GetPagesListName(sPWeb);
				if (string.IsNullOrWhiteSpace(pagesListName))
				{
					return;
				}
				using SPWeb sPWeb3 = sPWeb.Site.OpenWeb(sPWeb.ID);
				SPFolder folder = sPWeb3.GetFolder(pagesListName);
				if (folder != null && folder.Exists)
				{
					Microsoft.Office.Server.Search.Administration.FeatureUtility.Ensure14Folder(folder);
					UpgradePage(sPWeb3, folder, SearchFeaturesUtility.ConcatUrls(pagesListName, "default.aspx"), SearchFeaturesUtility.ConcatUrls(pagesListName, "14/default.aspx"), "_catalogs/masterpage/searchmain.aspx,", "_catalogs/masterpage/14/searchmain.aspx,");
					UpgradePage(sPWeb3, folder, SearchFeaturesUtility.ConcatUrls(pagesListName, "results.aspx"), SearchFeaturesUtility.ConcatUrls(pagesListName, "14/results.aspx"), "_catalogs/masterpage/searchresults.aspx,", "_catalogs/masterpage/14/searchresults.aspx,");
					UpgradePage(sPWeb3, folder, SearchFeaturesUtility.ConcatUrls(pagesListName, "advanced.aspx"), SearchFeaturesUtility.ConcatUrls(pagesListName, "14/advanced.aspx"), "_catalogs/masterpage/advancedsearchlayout.aspx,", "_catalogs/masterpage/14/advancedsearchlayout.aspx,");
					UpgradePage(sPWeb3, folder, SearchFeaturesUtility.ConcatUrls(pagesListName, "people.aspx"), "_catalogs/masterpage/searchmain.aspx,", "_catalogs/masterpage/14/searchmain.aspx,");
					UpgradePage(sPWeb3, folder, SearchFeaturesUtility.ConcatUrls(pagesListName, "peopleresults.aspx"), SearchFeaturesUtility.ConcatUrls(pagesListName, "14/peopleresults.aspx"), "_catalogs/masterpage/peoplesearchresults.aspx,", "_catalogs/masterpage/14/peoplesearchresults.aspx,");
				}
			}
			finally
			{
				if (sPEventReceiverDefinition != null)
				{
					using SPWeb sPWeb4 = sPWeb.Site.OpenWeb(sPWeb.ID);
					Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureAdded(sPEventReceiverDefinition, sPWeb4.EventReceivers);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1372689u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Activation failed: {0}", ex2);
		}
	}

	private void UpgradePage(SPWeb web, SPFolder baseFolder, string pageUrl, string layoutPage, string backupLayoutPage)
	{
		SPFile file = Microsoft.Office.Server.Search.Administration.FeatureUtility.GetFile(web, pageUrl);
		if (file != null)
		{
			Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureCheckedOut(file);
			FixPublishingPageLayout(file, layoutPage, backupLayoutPage);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.FixWebparts(file, baseFolder);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureApproved(file);
		}
	}

	private void UpgradePage(SPWeb web, SPFolder baseFolder, string pageUrl, string backupPageUrl, string layoutPage, string backupLayoutPage)
	{
		SPFile file = Microsoft.Office.Server.Search.Administration.FeatureUtility.GetFile(web, backupPageUrl);
		if (file != null)
		{
			ULS.SendTraceTag(1372690u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Backup file '{0}' already exists. Skipping...", file.ServerRelativeUrl);
			return;
		}
		SPFile file2 = Microsoft.Office.Server.Search.Administration.FeatureUtility.GetFile(web, pageUrl);
		if (file2 != null)
		{
			Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureCheckedOut(file2);
			FixPublishingPageLayout(file2, layoutPage, backupLayoutPage);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.FixWebparts(file2, baseFolder);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureApproved(file2);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.CopyFile(web, pageUrl, backupPageUrl);
			file = Microsoft.Office.Server.Search.Administration.FeatureUtility.GetFile(web, backupPageUrl);
			Microsoft.Office.Server.Search.Administration.FeatureUtility.EnsureApproved(file);
			ULS.SendTraceTag(1372691u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Deleteing original file '{0}'...", file2.ServerRelativeUrl);
			file2.Delete();
		}
	}

	private void FixPublishingPageLayout(SPFile file, string layoutPage, string backupLayoutPage)
	{
		if (file != null)
		{
			string text = file.Properties["PublishingPageLayout"] as string;
			if (Regex.IsMatch(text, layoutPage, RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant))
			{
				string text2 = Regex.Replace(text, layoutPage, backupLayoutPage, RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
				file.Properties["PublishingPageLayout"] = text2;
				ULS.SendTraceTag(1372692u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Updating PublishingPageLayout for file '{0}' from '{1}' to '{2}'...", file.ServerRelativeUrl, text, text2);
				file.Update();
			}
		}
	}
}
