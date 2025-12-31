using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[ActionBaseType(typeof(SPServerAction))]
[Guid("25E05409-C93C-4B3A-B973-071572C1F3F4")]
[TargetSchemaVersion("4.0.2.0")]
[TargetUpgradableObject(typeof(SPServer))]
internal sealed class SPServerSequence : SPPersistedObjectWssSequence
{
	private SPServer m_server;

	private SPServer Server
	{
		get
		{
			if (m_server == null)
			{
				m_server = base.UpgradableObject as SPServer;
			}
			return m_server;
		}
	}

	internal SPSearchServiceInstance SearchServiceInstance => Server.ServiceInstances.GetValue<SPSearchServiceInstance>();

	public override bool CanUpgrade
	{
		get
		{
			if (!Server.Id.Equals(SPServer.Local.Id))
			{
				return false;
			}
			return base.CanUpgrade;
		}
	}

	public override void PreUpgrade()
	{
		if (SPManager.Instance.Mode == Mode.InPlace)
		{
			base.Log.DebugTag(2474585u, string.Format(CultureInfo.InvariantCulture, "Ensuring that the WSS search Windows service ('{0}') from the previous product version is disabled and stopped. This service should already have been stopped by PSC.", new object[1] { "SPSearch" }));
			try
			{
				SPWindowsServiceInstance.Disable("SPSearch");
			}
			catch (Win32Exception ex)
			{
				base.Log.DebugTag(2474586u, "Cannot disable/stop the old WSS Search Windows service. Ignoring error " + ex.ErrorCode + " in B2B scenarios.");
			}
		}
		SPSearchServiceInstance local = SPSearchServiceInstance.Local;
		if (local != null)
		{
			base.Log.DebugTag(2474587u, string.Format(CultureInfo.InvariantCulture, "WSS search service instance: Status = '{0}'; Database {1}", new object[2]
			{
				local.Status.ToString(),
				(local.SearchDatabase == null) ? "does not exist" : "exists"
			}));
			base.Log.DebugTag(2474588u, string.Format(CultureInfo.InvariantCulture, "Ensuring that the WSS search Windows service ('{0}') is stopped", new object[1] { local.Service.Name }));
			local.Stop();
		}
		base.PreUpgrade();
	}

	public override void PostUpgrade()
	{
		if (base.Session.MajorVersionUpgrade)
		{
			base.Log.DebugTag(2474589u, "Running the PostUpgrade method to provision the job only for a V2V upgrade scenario.");
			SPSearchJobDefinition.ProvisionJob();
		}
	}

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		if (base.Session.MajorVersionUpgrade)
		{
			return;
		}
		foreach (SPServiceInstance serviceInstance in Server.ServiceInstances)
		{
			SPSearchServiceInstance sPSearchServiceInstance = serviceInstance as SPSearchServiceInstance;
			if (sPSearchServiceInstance == null)
			{
				continue;
			}
			base.Log.DebugTag(2474590u, string.Format(CultureInfo.InvariantCulture, "Found wss search service instance, status {0}", new object[1] { serviceInstance.Status.ToString() }));
			if (sPSearchServiceInstance.Status == SPObjectStatus.Online)
			{
				if (sPSearchServiceInstance.SearchDatabase != null)
				{
					base.HierarchyManager.AddNextLevelObject(Server, sPSearchServiceInstance.SearchDatabase);
				}
				else
				{
					base.Log.DebugTag(2474591u, string.Format(CultureInfo.InvariantCulture, "The local WSS search service instance has no database"));
				}
			}
		}
	}
}
