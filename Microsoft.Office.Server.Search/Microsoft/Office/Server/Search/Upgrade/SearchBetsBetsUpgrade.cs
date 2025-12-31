using System;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class SearchBetsBetsUpgrade : Microsoft.Office.Server.Search.Upgrade.SiteAction
{
	public override string Description => "O14-> O15 upgrader for best bets";

	public override void Upgrade()
	{
		base.Log.InfoTag(2474437u, "Enter: SearchBetsBetsUpgrade:Upgrade()");
		base.Log.InfoTag(2474438u, "SearchBetsBetsUpgrade: get site");
		try
		{
			SiteSettings siteSettings = new SiteSettings(base.Site);
			siteSettings.Upgrade(base.Log);
		}
		catch (SearchServiceNotFoundException)
		{
			base.Log.InfoTag(2474439u, "SearchBetsBetsUpgrade: search application proxy not found for site collection: " + base.Site.Url);
		}
		catch (SPEndpointAddressNotFoundException)
		{
			base.Log.InfoTag(2474440u, "SearchBetsBetsUpgrade: no endpoint addressed found for the SSA for site collection: " + base.Site.Url);
		}
		catch (Exception ex3)
		{
			base.Log.WarningTag(2474441u, "SearchBestBetsUpgrade: failed to upgrade best bets for site - " + base.Site.Url + ", error - " + ex3.Message);
		}
	}
}
