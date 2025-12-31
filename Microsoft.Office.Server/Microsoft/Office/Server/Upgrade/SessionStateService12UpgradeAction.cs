using System;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal sealed class SessionStateService12UpgradeAction : SessionStateServiceAction
{
	public override string Description => "Upgrade the Microsoft Office SessionStateService from O12 to O14.";

	public override void Upgrade()
	{
		try
		{
			base.Log.InfoTag(2467594u, string.Format(CultureInfo.InvariantCulture, "Started SessionStateServiceUpgradeAction.Upgrade: {0}", new object[1] { Description }));
			SessionStateService sessionStateService = (SessionStateService)base.UpgradableObject;
			if (sessionStateService == null)
			{
				base.Log.ErrorTag(2467595u, "Upgrader expected a SessionStateService as the target upgradable object.");
				return;
			}
			int count = new SharedResourceProviderCollection(sessionStateService.Farm).Count;
			bool sessionStateEnabled = sessionStateService.m_SessionStateEnabled;
			bool sessionStateEnabled2 = sessionStateService.SessionStateEnabled;
			base.Log.InfoTag(2467596u, string.Format(CultureInfo.InvariantCulture, "Updating the SessionStateService... (SSPs on farm: {0}, O12 Enabled: {1}, O14 Enabled: {2})", new object[3] { count, sessionStateEnabled, sessionStateEnabled2 }));
			if (count < 1)
			{
				base.Log.InfoTag(2467597u, "Not enabling SessionStateService since there were no O12 SSPs.");
				return;
			}
			if (!sessionStateEnabled)
			{
				base.Log.InfoTag(2467598u, "Not enabling SessionStateService since it was disabled in O12.");
				return;
			}
			if (sessionStateEnabled2)
			{
				base.Log.InfoTag(2467599u, "Not enabling SessionStateService since it is already enabled in O14.");
				return;
			}
			sessionStateService.SessionStateEnabled = true;
			sessionStateService.Update();
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2467600u, "SessionStateServiceUpgradeAction.Upgrade encountered an unexpected exception.");
			base.Log.InfoTag(2467601u, ex.ToString());
			base.Log.InfoTag(2467602u, ex.StackTrace);
			throw;
		}
		finally
		{
			base.Log.InfoTag(2467603u, "Finished SessionStateServiceUpgradeAction.Upgrade");
		}
	}
}
