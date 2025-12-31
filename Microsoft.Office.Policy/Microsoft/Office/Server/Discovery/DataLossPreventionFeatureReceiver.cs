using System;
using System.Collections.Generic;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Discovery.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery;

internal class DataLossPreventionFeatureReceiver : SPFeatureReceiver
{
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
		if (properties == null || properties.Feature == null)
		{
			return;
		}
		Log.InfoTag(9209877u, "Data loss prevention feature is activating!");
		if (properties.Feature.Parent is SPWeb sPWeb && Microsoft.Office.RecordsManagement.Internal.Utility.IsMossEnterpriseEnabled())
		{
			SPNavigation sPNavigation = null;
			SPNavigationNodeCollection sPNavigationNodeCollection = null;
			sPNavigation = sPWeb.Navigation;
			if (sPNavigation != null)
			{
				sPNavigationNodeCollection = sPNavigation.QuickLaunch;
			}
			sPNavigationNodeCollection?.AddAsLast(new SPNavigationNode("$Resources:dlccore,EDiscoveryDLPQueriesListTitle;", EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.DlpQueryMainPage)));
		}
		Log.InfoTag(9209878u, "Data loss prevention feature is activated!");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null || properties.Feature == null || properties.Feature.Parent == null || upgradeActionName == null)
		{
			return;
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			Log.ErrorTag(17056611u, "Web is null");
		}
		else
		{
			if (upgradeActionName == "AddWebPartAsFirst")
			{
				SPFile file = sPWeb.GetFile("DlpSearchExport.aspx");
				if (file == null || !file.Exists)
				{
					return;
				}
				try
				{
					Log.InfoTag(17056640u, "Start adding web part.");
					if (file.CheckOutType != SPFile.SPCheckOutType.None)
					{
						file.UndoCheckOut();
					}
					file.CheckOut();
					Log.InfoTag(17056641u, "Check out File");
					SPLimitedWebPartManager limitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
					Log.InfoTag(17056642u, "Moving existing web parts.");
					foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in limitedWebPartManager.WebParts)
					{
						limitedWebPartManager.MoveWebPart(webPart, webPart.ZoneID, webPart.ZoneIndex + 1);
					}
					Log.InfoTag(17056643u, "Adding new web part.");
					DLPContentEditorWebPart dLPContentEditorWebPart = new DLPContentEditorWebPart();
					dLPContentEditorWebPart.ChromeType = PartChromeType.None;
					dLPContentEditorWebPart.ChromeState = PartChromeState.Normal;
					dLPContentEditorWebPart.ContentShowBegin = "\r\n                            <span class=\"ms-textLarge\">\r\n                                <p>$Resources:dlccore,DLPQueryInfo;</p>\r\n                                <p><a href='javascript:HelpWindowKey(\"WSSEndUser_DLPQueriesAndPolicies\")'>$Resources:dlccore,CSH_DLPQueriesAndPolicies;</a></p>\r\n                            </span>\r\n                            ";
					dLPContentEditorWebPart.ContentSPOHidden = "";
					dLPContentEditorWebPart.ContentShowEnd = "";
					limitedWebPartManager.AddWebPart(dLPContentEditorWebPart, "QueryAndExportDescription", 1);
					Log.InfoTag(17056644u, "Upgrade action completed.");
					return;
				}
				catch (Exception ex)
				{
					Log.ErrorTag(17056645u, ex.ToString());
					throw;
				}
				finally
				{
					file.CheckIn(string.Empty);
				}
			}
			if (!(upgradeActionName == "DeleteDLPQueryNavigationNode"))
			{
				return;
			}
			Log.InfoTag(17170883u, "Entering into DeleteDLPQueryNavigationNode upgrade action");
			SPNavigation sPNavigation = null;
			SPNavigationNodeCollection sPNavigationNodeCollection = null;
			sPNavigation = sPWeb.Navigation;
			if (sPNavigation != null)
			{
				sPNavigationNodeCollection = sPNavigation.QuickLaunch;
			}
			if (sPNavigationNodeCollection != null && !Microsoft.Office.RecordsManagement.Internal.Utility.IsMossEnterpriseEnabled())
			{
				bool flag = false;
				foreach (SPNavigationNode item in sPNavigationNodeCollection)
				{
					if (item != null && item.Url != null && item.Url.EndsWith(EcmCommonUrls.GetUrl(sPWeb, EcmCommonUrls.Id.DlpQueryMainPage), StringComparison.InvariantCultureIgnoreCase))
					{
						Log.InfoTag(17170884u, "Deleting navigation node with url: " + item.Url);
						sPNavigationNodeCollection.Delete(item);
						flag = true;
					}
				}
				if (flag)
				{
					sPWeb.Update();
				}
			}
			Log.InfoTag(17170885u, "Finishing DeleteDLPQueryNavigationNode upgrade action");
		}
	}
}
