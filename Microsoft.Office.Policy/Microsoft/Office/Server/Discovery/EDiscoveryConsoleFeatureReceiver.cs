using System;
using System.Collections.Generic;
using System.Reflection;
using System.Threading;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.Server.Discovery.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery;

internal class EDiscoveryConsoleFeatureReceiver : SPFeatureReceiver
{
	private const string AllowSubsOnTopNavigation = "AllowSubwebsOnTopNavigation";

	private SPLog log;

	private SPLog Log
	{
		get
		{
			if (log == null)
			{
				log = SPLog.GetInstance(GetType());
			}
			return log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null || properties.Feature == null || !(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		if (!sPSite.RootWeb.AllProperties.ContainsKey("AllowSubwebsOnTopNavigation"))
		{
			sPSite.RootWeb.AllProperties.Add("AllowSubwebsOnTopNavigation", false.ToString());
		}
		else
		{
			sPSite.RootWeb.AllProperties["AllowSubwebsOnTopNavigation"] = false.ToString();
		}
		SPNavigationNodeCollection quickLaunch = sPSite.RootWeb.Navigation.QuickLaunch;
		if (quickLaunch != null)
		{
			for (int num = quickLaunch.Count - 1; num >= 0; num--)
			{
				quickLaunch[num].Delete();
			}
			quickLaunch.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoveryCasesQuickLaunchTitle;", sPSite.RootWeb.Url + "/" + Microsoft.SharePoint.Utilities.SPUtility.GetLayoutsFolder(sPSite) + "/viewcases.aspx"));
		}
		ProjectPolicy projectPolicy = ProjectPolicy.CreateProjectPolicy(sPSite, Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCasePolicyTitle;", null, sPSite.RootWeb.Language));
		projectPolicy.Description = Microsoft.SharePoint.Utilities.SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCasePolicyDescription;", null, sPSite.RootWeb.Language);
		projectPolicy.Save();
		projectPolicy.Update();
		if (!sPSite.RootWeb.AllProperties.ContainsKey("CaseCloseContentTypeId"))
		{
			sPSite.RootWeb.AllProperties.Add("CaseCloseContentTypeId", projectPolicy.ContentTypeId.ToString());
		}
		else
		{
			sPSite.RootWeb.AllProperties["CaseCloseContentTypeId"] = projectPolicy.ContentTypeId.ToString();
		}
		sPSite.RootWeb.Update();
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		string fullName = executingAssembly.FullName;
		SPList projectPolicyItemList = ProjectPolicyItemListUtility.GetProjectPolicyItemList(sPSite);
		SPEventReceiverDefinition sPEventReceiverDefinition = projectPolicyItemList.EventReceivers.Add();
		sPEventReceiverDefinition.Name = "CaseCloseEventReceiver";
		sPEventReceiverDefinition.Type = SPEventReceiverType.ItemUpdated;
		sPEventReceiverDefinition.Assembly = fullName;
		sPEventReceiverDefinition.Class = "Microsoft.Office.Server.Discovery.CaseCloseEventReceiver";
		sPEventReceiverDefinition.Synchronization = SPEventReceiverSynchronization.Asynchronous;
		sPEventReceiverDefinition.Update();
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	private void CheckoutFile(SPFile file)
	{
		if (file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			file.UndoCheckOut();
		}
		file.CheckOut();
		Log.InfoTag(9315491u, "Check out File");
	}

	private void CheckInFile(SPFile file)
	{
		file.CheckIn(string.Empty);
	}

	private int GetMaxZoneIndexForZoneId(SPLimitedWebPartManager manager, string zoneId)
	{
		int num = -1;
		SPLimitedWebPartCollection webParts = manager.WebParts;
		foreach (Microsoft.SharePoint.WebPartPages.WebPart item in webParts)
		{
			if (string.Equals(zoneId, manager.GetZoneID(item), StringComparison.OrdinalIgnoreCase) && num < item.ZoneIndex)
			{
				num = item.ZoneIndex;
			}
		}
		return num;
	}

	private DLPContentEditorWebPart CreateWebPart(string pagewelcomecontentShowBegin, string pageWCotentHidden, string pageWContentShowEnd)
	{
		DLPContentEditorWebPart dLPContentEditorWebPart = new DLPContentEditorWebPart();
		dLPContentEditorWebPart.ChromeType = PartChromeType.None;
		dLPContentEditorWebPart.ChromeState = PartChromeState.Normal;
		dLPContentEditorWebPart.ContentShowBegin = pagewelcomecontentShowBegin;
		dLPContentEditorWebPart.ContentSPOHidden = pageWCotentHidden;
		dLPContentEditorWebPart.ContentShowEnd = pageWContentShowEnd;
		return dLPContentEditorWebPart;
	}

	private void DeleteWebPart(SPLimitedWebPartManager manager, string zoneId, int zoneIndex)
	{
		SPLimitedWebPartCollection webParts = manager.WebParts;
		foreach (Microsoft.SharePoint.WebPartPages.WebPart item in webParts)
		{
			if (string.Equals(zoneId, manager.GetZoneID(item), StringComparison.OrdinalIgnoreCase) && item.ZoneIndex == zoneIndex)
			{
				manager.DeleteWebPart(item);
				break;
			}
		}
	}

	private bool IsCriticalException(Exception exception)
	{
		Type type = exception.GetType();
		if (!type.Equals(typeof(StackOverflowException)) && !type.Equals(typeof(OutOfMemoryException)) && !type.Equals(typeof(InvalidProgramException)))
		{
			return type.Equals(typeof(ThreadAbortException));
		}
		return true;
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null || properties.Feature == null || properties.Feature.Parent == null || upgradeActionName == null)
		{
			return;
		}
		SPSite sPSite = properties.Feature.Parent as SPSite;
		switch (upgradeActionName)
		{
		case "ActivateDLPFeature":
			if (sPSite.RootWeb.Features[DlcFeatureIds.EDiscoveryDataLossPrevention] == null)
			{
				Log.InfoTag(9315520u, "Start activating EDiscoveryDataLossPrevention feature.");
				sPSite.RootWeb.Features.Add(DlcFeatureIds.EDiscoveryDataLossPrevention);
				Log.InfoTag(9315521u, "Finished activating EDiscoveryDataLossPrevention feature.");
			}
			break;
		case "AddQueryWebPart":
		{
			if (sPSite == null || sPSite.Url == null)
			{
				string output = ((sPSite != null) ? "Site url is null." : "Site is null.");
				Log.ErrorTag(9315522u, output);
				break;
			}
			SPFile file2 = sPSite.RootWeb.GetFile("default.aspx");
			if (file2 == null || !file2.Exists)
			{
				break;
			}
			try
			{
				Log.InfoTag(9315523u, "Start upgrading EDiscoveryConsoleFeature.");
				CheckoutFile(file2);
				SPLimitedWebPartManager limitedWebPartManager2 = file2.GetLimitedWebPartManager(PersonalizationScope.Shared);
				Log.InfoTag(9315524u, "Deleteing old ediscovery center welcome webpart");
				DeleteWebPart(limitedWebPartManager2, "Top_Left", 1);
				Log.InfoTag(9315525u, "Adding new ediscovery center welcome webpart");
				string pagewelcomecontentShowBegin = "&lt;h1&gt;$Resources:dlccore,EDiscoveryConsoleWelcome;&lt;/h1&gt;\r\n                                    &lt;ul&gt;&lt;li&gt;$Resources:dlccore,EDiscoveryConsoleWelcomeDescription1;&lt;/li&gt;&lt;BR/&gt;";
				string pageWCotentHidden = "&lt;li&gt;$Resources:dlccore,EDiscoveryConsoleWelcomeDescription2;&lt;/li&gt;";
				string pageWContentShowEnd = "&lt;/ul&gt;";
				DLPContentEditorWebPart webPart2 = CreateWebPart(pagewelcomecontentShowBegin, pageWCotentHidden, pageWContentShowEnd);
				limitedWebPartManager2.AddWebPart(webPart2, "Top_Left", 1);
				Log.InfoTag(9315526u, "Adding link webpart to dlp mainpage");
				string pageWCotentHidden2 = "<div><button onclick=" + SPHttpUtility.AddQuote("javascript:STSNavigate('" + EcmCommonUrls.GetUrlRaw(EcmCommonUrls.Id.DlpQueryMainPage) + "');return false;") + "type='submit'><nobr><img style='vertical-align:middle' alt='$Resources:dlccore,EDiscoveryDlpSearchExportLink;' \r\n                                                    src='" + Microsoft.SharePoint.Utilities.SPUtility.GetImageUrlWithRevision(Microsoft.SharePoint.Utilities.SPUtility.ContextImagesRoot + "DlpQuery.png") + "?rev=40'/></img>$Resources:dlccore,EDiscoveryDlpSearchExportLink;</nobr></button></div>";
				DLPContentEditorWebPart webPart3 = CreateWebPart("", pageWCotentHidden2, "");
				int maxZoneIndexForZoneId = GetMaxZoneIndexForZoneId(limitedWebPartManager2, "Top_Right");
				limitedWebPartManager2.AddWebPart(webPart3, "Top_Right", maxZoneIndexForZoneId + 1);
				Log.InfoTag(9315527u, "Finished upgrading EDiscoveryConsoleFeature.");
				break;
			}
			catch (Exception ex2)
			{
				if (IsCriticalException(ex2))
				{
					throw;
				}
				Log.ErrorTag(9315528u, ex2.ToString());
				break;
			}
			finally
			{
				CheckInFile(file2);
			}
		}
		case "ReplacePngIconWithFabric":
		{
			if (sPSite == null)
			{
				Log.ErrorTag(17056646u, "Site is null");
				break;
			}
			SPFile file = sPSite.RootWeb.GetFile("default.aspx");
			if (file == null || !file.Exists)
			{
				break;
			}
			try
			{
				Log.InfoTag(17056647u, "Start replacing icon.");
				CheckoutFile(file);
				SPLimitedWebPartManager limitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				Log.InfoTag(17056648u, "Searching for target web part...");
				DLPContentEditorWebPart dLPContentEditorWebPart = null;
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart4 in limitedWebPartManager.WebParts)
				{
					if (webPart4 is DLPContentEditorWebPart && webPart4.ZoneID == "Top_Right")
					{
						DLPContentEditorWebPart dLPContentEditorWebPart2 = (DLPContentEditorWebPart)webPart4;
						if (dLPContentEditorWebPart2.ContentSPOHidden.Contains("DlpQuery.png"))
						{
							dLPContentEditorWebPart = dLPContentEditorWebPart2;
							break;
						}
					}
				}
				if (dLPContentEditorWebPart == null)
				{
					Log.InfoTag(17056649u, "Cannot find target web part.");
					break;
				}
				Log.InfoTag(17056650u, "Replacing web part content.");
				dLPContentEditorWebPart.ContentSPOHidden = "<div><button onclick=" + SPHttpUtility.AddQuote("javascript:STSNavigate('" + EcmCommonUrls.GetUrlRaw(EcmCommonUrls.Id.DlpQueryMainPage) + "');return false;") + "type='submit'><nobr><i class='ms-Icon--documentLock2-small' title='$Resources:dlccore,EDiscoveryDlpSearchExportLink;' ></i>$Resources:dlccore,EDiscoveryDlpSearchExportLink;</nobr></button></div>";
				Log.InfoTag(17056651u, "Saving changes.");
				limitedWebPartManager.SaveChanges(dLPContentEditorWebPart);
				Log.InfoTag(17056652u, "Upgrade action completed.");
				break;
			}
			catch (Exception ex)
			{
				if (IsCriticalException(ex))
				{
					throw;
				}
				Log.ErrorTag(17056653u, ex.ToString());
				break;
			}
			finally
			{
				CheckInFile(file);
			}
		}
		}
	}
}
