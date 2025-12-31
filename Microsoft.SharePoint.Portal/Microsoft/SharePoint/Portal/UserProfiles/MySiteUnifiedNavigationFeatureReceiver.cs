using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteUnifiedNavigationFeatureReceiver : MySiteUpgraderBase
{
	private const string MySite_RecentQuickLaunchUpgraded = "mysite_recentquicklaunchupgraded";

	private const string IsUpgradedValue = "1";

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		base.Log.InfoTag(2455008u, "Begin Activating My Site Unified Navigation Feature");
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotWebScope"));
		}
		DoMySite_DeactivateO14Navigation(sPWeb);
		base.Log.InfoTag(2455009u, "Reopening web to insure it has not been changed by another process.");
		using (SPWeb sPWeb2 = sPWeb.Site.OpenWeb())
		{
			base.Log.InfoTag(2455010u, "Updating fresh web for My Site Unified Navigation Feature.");
			sPWeb2.CustomMasterUrl = UrlUtility.EnsureNoTrailingSlash(sPWeb.ServerRelativeUrl) + "/_catalogs/masterpage/mysite15.master";
			sPWeb2.MasterUrl = UrlUtility.EnsureNoTrailingSlash(sPWeb.ServerRelativeUrl) + "/_catalogs/masterpage/mysite15.master";
			base.Log.InfoTag(2455011u, "Updating Quick Launch for My Site Unified Navigation Feature.");
			DoMySite_RecentQuickLaunchUpgrade(sPWeb2, doUpdate: false);
			sPWeb2.HideSiteContentsLink = true;
			sPWeb2.Update();
		}
		base.Log.InfoTag(2455040u, "End Activating My Site Unified Navigation Feature");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		base.Log.InfoTag(2455041u, "Begin Deactivating My Site Unified Navigation Feature");
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotWebScope"));
		}
		base.Log.InfoTag(2455042u, "Reopening web to insure it has not been changed by another process.");
		using (SPWeb sPWeb2 = sPWeb.Site.OpenWeb())
		{
			base.Log.InfoTag(2455043u, "Updating fresh web for My Site Unified Navigation Feature.");
			sPWeb2.CustomMasterUrl = UrlUtility.EnsureNoTrailingSlash(sPWeb.ServerRelativeUrl) + "/_catalogs/masterpage/seattle.master";
			sPWeb2.MasterUrl = UrlUtility.EnsureNoTrailingSlash(sPWeb.ServerRelativeUrl) + "/_catalogs/masterpage/seattle.master";
			sPWeb2.Update();
		}
		base.Log.InfoTag(2455044u, "End Deactivating My Site Unified Navigation Feature");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		SPFeature feature = properties.Feature;
		if (!(feature.Parent is SPWeb sPWeb))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotWebScope"));
		}
		base.Log.InfoTag(2455045u, "Begin Do" + upgradeActionName + "() [SPWeb Url=" + sPWeb.Url + "]");
		switch (upgradeActionName)
		{
		case "MySite_RecentQuickLaunchUpgrade":
			DoMySite_RecentQuickLaunchUpgrade(sPWeb, doUpdate: true);
			break;
		case "DeactivateO14Navigation":
			DoMySite_DeactivateO14Navigation(sPWeb);
			break;
		}
		base.Log.InfoTag(2455046u, "End Do" + upgradeActionName + "() [SPWeb Url=" + sPWeb.Url + "]");
	}

	private static string GetNavigationLinkLoggingName(SPNavigationNode link)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}|{1}|{2}", new object[3] { link.Id, link.Title, link.Url });
	}

	private void DoMySite_RecentQuickLaunchUpgrade(SPWeb rootWeb, bool doUpdate)
	{
		if (rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455047u, "Begin DoMySite_RecentQuickLaunchUpgrade() [SPWeb Url=" + rootWeb.Url + "]");
			if (string.Equals(rootWeb.Properties["mysite_recentquicklaunchupgraded"], "1", StringComparison.OrdinalIgnoreCase))
			{
				base.Log.InfoTag(2455048u, "DoMySite_RecentQuickLaunchUpgraded is \"1\". This upgrade action has already been run and does not need to be run again.");
				base.Log.InfoTag(2455049u, "End DoMySite_RecentQuickLaunchUpgrade() [SPWeb Url=" + rootWeb.Url + "]");
				return;
			}
			SPNavigation navigation = rootWeb.Navigation;
			SPNavigationNodeCollection quickLaunch = navigation.QuickLaunch;
			SPNavigationNode sPNavigationNode = MySiteUpgraderBase.TryGetQuickLaunchNodeById(navigation, 1033);
			if (sPNavigationNode != null)
			{
				base.Log.InfoTag(2455050u, "Recent node exists");
			}
			else
			{
				base.Log.InfoTag(2455051u, "Recent node does not exist");
			}
			List<SPNavigationNode> list = new List<SPNavigationNode>();
			base.Log.InfoTag(2455052u, "Gathering links");
			foreach (SPNavigationNode item2 in quickLaunch)
			{
				if (item2.Id == 1033)
				{
					continue;
				}
				foreach (SPNavigationNode child in item2.Children)
				{
					list.Add(child);
				}
			}
			foreach (SPNavigationNode item3 in list.OrderByDescending((SPNavigationNode link) => link.Id))
			{
				string navigationLinkLoggingName = GetNavigationLinkLoggingName(item3);
				base.Log.InfoTag(2455053u, "Processing Link {0} with ParentId {1}", navigationLinkLoggingName, item3.ParentId);
				bool flag = item3.ParentId < 2000;
				bool flag2 = false;
				if (item3.Url.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					CompareInfo compareInfo = CultureInfo.InvariantCulture.CompareInfo;
					flag2 = compareInfo.IsPrefix(item3.Url, rootWeb.Site.ServerRelativeUrl, CompareOptions.IgnoreCase);
				}
				base.Log.InfoTag(2455054u, "IsSystemGroup = {0}; IsSystemLink = {1}", flag, flag2);
				if (flag2)
				{
					base.Log.InfoTag(2455055u, "Deleting system link");
					item3.Parent.Children.Delete(item3);
				}
				else if (flag)
				{
					base.Log.InfoTag(2455056u, "User link found in system group. Re-parenting to quick launch");
					item3.MoveToFirst(quickLaunch);
				}
			}
			base.Log.InfoTag(2455057u, "Post-Processing headings");
			SPNavigationNode nodeById = navigation.GetNodeById(1025);
			quickLaunch = nodeById.Children;
			List<SPNavigationNode> list2 = new List<SPNavigationNode>();
			foreach (SPNavigationNode item4 in quickLaunch)
			{
				string navigationLinkLoggingName2 = GetNavigationLinkLoggingName(item4);
				base.Log.InfoTag(2455058u, "Processing heading {0}", navigationLinkLoggingName2);
				if (item4.Id < 2000 && item4.Id != 1033)
				{
					if (item4.Children.Count == 0)
					{
						base.Log.InfoTag(2455059u, "Marking empty system heading for deletion");
						list2.Add(item4);
					}
					else
					{
						base.Log.WarningTag(2455060u, "System heading is not empty: {0}", navigationLinkLoggingName2);
					}
				}
			}
			base.Log.InfoTag(2455061u, "Deleting empty system headings");
			foreach (SPNavigationNode item5 in list2)
			{
				string navigationLinkLoggingName3 = GetNavigationLinkLoggingName(item5);
				base.Log.InfoTag(2455062u, "Deleting {0}", navigationLinkLoggingName3);
				item5.Delete();
			}
		}
		base.Log.InfoTag(2455063u, "Marking DoMySite_RecentQuickLaunchUpgrade as complete [SPWeb Url=" + rootWeb.Url + "]");
		rootWeb.Properties["mysite_recentquicklaunchupgraded"] = "1";
		if (doUpdate)
		{
			rootWeb.Update();
			base.Log.InfoTag(2455064u, "DoMySite_RecentQuickLaunchUpgrade : Web.Update() [SPWeb Url=" + rootWeb.Url + "]");
		}
		base.Log.InfoTag(2455065u, "End DoMySite_RecentQuickLaunchUpgrade() [SPWeb Url=" + rootWeb.Url + "]");
	}

	private void DoMySite_DeactivateO14Navigation(SPWeb web)
	{
		if (web == null || web.Features[MySiteConstants.PeopleMySiteNavigationGuid] == null)
		{
			return;
		}
		base.Log.InfoTag(2455066u, "Begin DoMySite_DeactivateO14Navigation [SPSite Url=" + web.Site.Url + "] [WebTemplateId=" + web.WebTemplateId + "]");
		try
		{
			UpgradeUtility.DeactivateFeature(base.Log, web.Features, MySiteConstants.PeopleMySiteNavigationGuid);
			base.Log.InfoTag(2455067u, "Deactivated My Site Global Navigation Feature (id=" + MySiteConstants.PeopleMySiteNavigationGuid.ToString() + ") on [SPSite Url=" + web.Site.Url + "] [WebTemplateId=" + web.WebTemplateId + "]");
		}
		catch (Exception ex)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.AppendLine("DoMySite_DeactivateO14Navigation: Unexpected error: ");
			stringBuilder.AppendLine("Exception Message: ");
			stringBuilder.Append(ex.Message);
			stringBuilder.AppendLine("Inner Exception: ");
			stringBuilder.Append(ex.InnerException);
			base.Log.ErrorTag(2455068u, stringBuilder.ToString());
		}
		finally
		{
			base.Log.InfoTag(2455069u, "End DoMySite_DeactivateO14Navigation [SPSite Url=" + web.Site.Url + "] [WebTemplateId=" + web.WebTemplateId + "]");
		}
	}
}
