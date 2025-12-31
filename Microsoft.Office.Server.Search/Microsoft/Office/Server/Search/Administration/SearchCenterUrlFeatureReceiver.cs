using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SearchCenterUrlFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	public SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1684824377u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Installed Search Center Onet feature.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1712340u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Activating Search Center URL Feature");
		try
		{
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			if (properties.Feature == null)
			{
				throw new ArgumentNullException("properties.Feature");
			}
			if (!(properties.Feature.Parent is SPWeb sPWeb))
			{
				throw new ArgumentNullException("properties.Feature.Parent");
			}
			sPWeb.NoCrawl = true;
			sPWeb.Update();
			ULS.SendTraceTag(1684824624u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "Marked the current web {0} with NoCrawl=true", sPWeb.Url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684824625u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, ex.ToString());
		}
		ULS.SendTraceTag(1684824626u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Activated Search Center Url Feature");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1684824627u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Deactivated Search Center Url Feature");
	}
}
