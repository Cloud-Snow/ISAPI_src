using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWikiPageHomePageFeatureReceiver : SPFeatureReceiver
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		string strUrl = SPUtility.EnsureWikiPageHomePage(sPWeb, SPUtility.ProvisionWikiPageHomePage);
		SPFolder rootFolder = sPWeb.RootFolder;
		string welcomePage = rootFolder.WelcomePage;
		SPFeaturePropertyCollection properties2 = properties.Feature.Properties;
		if (properties2["OldWelcomePage"] == null)
		{
			properties2.Add(new SPFeatureProperty(properties2, "OldWelcomePage", welcomePage));
			properties2.Update();
		}
		string webRelativeUrlFromUrl = sPWeb.GetWebRelativeUrlFromUrl(strUrl);
		rootFolder.WelcomePage = webRelativeUrlFromUrl;
		rootFolder.Update();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(SPResource.GetString("NoWebException"));
		}
		SPFeaturePropertyCollection properties2 = properties.Feature.Properties;
		SPFeatureProperty sPFeatureProperty = properties2["OldWelcomePage"];
		if (sPFeatureProperty != null)
		{
			SPFolder rootFolder = sPWeb.RootFolder;
			rootFolder.WelcomePage = sPFeatureProperty.Value;
			rootFolder.Update();
		}
		else
		{
			ULS.SendTraceTag(880423794u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[WikiPageHomePage] OldWelcomePage feature property not found for web at " + sPWeb.ServerRelativeUrl);
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		if (sPWeb == null)
		{
			throw new SPException(SPResource.GetString(sPWeb.UICulture, "NoWebException"));
		}
		if (upgradeActionName.Equals("WebPartPage"))
		{
			SPList sitePagesLibrary = sPWeb.SitePagesLibrary;
			if (sitePagesLibrary != null)
			{
				sPWeb.Lists.EnsureSitePagesWebPartContentType(sPWeb, sitePagesLibrary);
			}
		}
		base.FeatureUpgrading(properties, upgradeActionName, parameters);
	}

	public SPWikiPageHomePageFeatureReceiver()
	{
	}
}
