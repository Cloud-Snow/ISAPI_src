using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.1.0")]
internal class GathererUpgrade1Registry : SPServerAction
{
	public override string Description => "Gatherer Upgrade #1 - Registry";

	public override void Upgrade()
	{
		try
		{
			base.Log.DebugTag(2474498u, "Started GathererUpgrade1Registry.Upgrade");
			SPSearchServiceInstance searchServiceInstance = base.SearchServiceInstance;
			if (searchServiceInstance == null)
			{
				base.Log.DebugTag(2474499u, "No SPSearchServiceInstance on this server. GathererUpgrade1Registry action is skipped.");
				return;
			}
			using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Global\\Gathering Manager", writable: true);
			if (registryKey != null && registryKey.GetValue("PluginPingFrequency") != null)
			{
				registryKey.SetValue("PluginPingFrequency", 1);
			}
		}
		finally
		{
			base.Log.DebugTag(2474500u, "Finished GathererUpgrade1Registry.Upgrade");
		}
	}
}
