using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SiteServicesAddinsFeatureHandler : SPFeatureReceiver
{
	private SPSite site;

	private SPWeb web;

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		Init(properties);
		using (web = site.OpenWeb(site.RootWeb.ID))
		{
			SPLog instance = SPLog.GetInstance(typeof(SiteServicesAddinsFeatureHandler));
			instance.Info("Running upgrader for {0}...", upgradeActionName);
			switch (upgradeActionName)
			{
			case "ChangeToPropertyBag":
				DeleteAddinsList();
				break;
			case "UpgradeReusableContentForSocialPlugin":
				DeleteSocialPluginView();
				break;
			case "CleanUpReusableContentForSocialPlugin":
				UnmodifyReusableContent();
				break;
			}
		}
	}

	private void Init(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(site = properties.Feature.Parent as SPSite, "properties.Feature.Parent");
	}

	private void UnmodifyReusableContent()
	{
		if (CommonUtilities.TryGetListByUrl(web, "ReusableContent", out var list))
		{
			if (list.Fields.ContainsField("SiteServicesAddinsControlId"))
			{
				SPField field = list.Fields.GetField("SiteServicesAddinsControlId");
				if (field != null)
				{
					field.Hidden = false;
					field.Update();
					field.Delete();
					list.Update();
				}
			}
			if (list.Views == null)
			{
				return;
			}
			SPView socialPluginView = GetSocialPluginView(list.Views);
			if (socialPluginView != null)
			{
				list.Views.Delete(socialPluginView.ID);
				list.Update();
			}
			if (list.Fields.ContainsField("ContentCategory") && list.Fields.GetField("ContentCategory") is SPFieldChoice sPFieldChoice)
			{
				if (sPFieldChoice.Choices.Contains(SiteServicesAddinsDefines.SiteServicesAddinsReusableContentCategory))
				{
					sPFieldChoice.Choices.Remove(SiteServicesAddinsDefines.SiteServicesAddinsReusableContentCategory);
				}
				sPFieldChoice.Update();
			}
		}
		else
		{
			ULS.SendTraceTag(2238095u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Could not find Reusable Content List during SiteServicesAddins feature activation");
		}
	}

	private static SPView GetSocialPluginView(SPViewCollection viewCollection)
	{
		return viewCollection.Cast<SPView>().FirstOrDefault((SPView view) => string.Equals(view.Title, SiteServicesAddinsDefines.SiteServicesAddinsReusableContentSocialPluginView, StringComparison.OrdinalIgnoreCase));
	}

	private void DeleteAddinsList()
	{
		try
		{
			SPListCollection lists = web.Lists;
			SPList sPList = lists.TryGetList("SiteServicesAddins");
			if (sPList != null)
			{
				lists.Delete(sPList.ID);
			}
		}
		catch (Exception)
		{
			ULS.SendTraceTag(2238096u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Could not delete SiteServicesAddins List during SiteServicesAddins feature upgrade");
		}
	}

	private void DeleteSocialPluginView()
	{
		if (CommonUtilities.TryGetListByUrl(web, "ReusableContent", out var list))
		{
			if (list.Views != null)
			{
				SPView sPView = list.Views.Cast<SPView>().FirstOrDefault((SPView view) => string.Equals(view.Title, "SocialPluginView", StringComparison.OrdinalIgnoreCase));
				if (sPView != null)
				{
					list.Views.Delete(sPView.ID);
					list.Update();
				}
			}
		}
		else
		{
			ULS.SendTraceTag(2238097u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Could not find Reusable Content List during SiteServicesAddins feature upgrade");
		}
	}
}
