using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteNavigationFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	private SPLog Log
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
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2454995u, "Activating My Site Navigation Feature");
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature.Parent is SPWeb sPWeb)
		{
			sPWeb.AllProperties["AllowSubwebsOnTopNavigation"] = true.ToString();
			sPWeb.Update();
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2454996u, "Deactivating My Site Navigation Feature");
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature.Parent is SPWeb sPWeb && sPWeb.AllProperties.ContainsKey("AllowSubwebsOnTopNavigation"))
		{
			sPWeb.AllProperties.Remove("AllowSubwebsOnTopNavigation");
			sPWeb.Update();
		}
	}
}
