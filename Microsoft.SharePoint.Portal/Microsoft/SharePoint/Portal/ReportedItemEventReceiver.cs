using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Portal;

internal sealed class ReportedItemEventReceiver : SPItemEventReceiver
{
	public override void ItemDeleting(SPItemEventProperties properties)
	{
		base.EventFiringEnabled = false;
		try
		{
			List<int> list = new List<int>();
			list.Add(properties.ListItemId);
			CommunityModeration.DeleteAbuseReports(properties.Web, properties.ListId, list);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(895106u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "ReportedItemEventReceiver.ItemDeleting() exception {0}", ex.Message);
		}
		finally
		{
			base.EventFiringEnabled = true;
		}
	}
}
