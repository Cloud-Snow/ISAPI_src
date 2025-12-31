using System;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Search.Upgrade.ServerAction))]
[Guid("67404F49-0660-4FAA-BB1D-BDD1704FCCB2")]
[TargetSchemaVersion("13.0.3.0")]
[TargetUpgradableObject(typeof(SPServer))]
internal sealed class ServerSequence : SPPersistedObjectSequence, IBuildVersioned
{
	private static readonly Guid BuildVersionGuid = new Guid("53D65723-A256-48D7-A477-1D3466089EEF");

	private SPServer m_server;

	internal SPServer Server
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

	internal SearchServiceInstance SearchServiceInstance => Server.ServiceInstances.GetValue<SearchServiceInstance>();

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

	Version IBuildVersioned.BuildVersion
	{
		get
		{
			Version version = GetVersion(BuildVersionGuid);
			if (version == null)
			{
				version = Microsoft.Search.Upgrade.Constant.OSearch2010RTMVersion;
			}
			base.Log.DebugTag(2474569u, string.Format(CultureInfo.InvariantCulture, "Search ServerSequence returns BuildVersion '{0}'", new object[1] { (version == null) ? "(null)" : version.ToString() }));
			return version;
		}
		set
		{
			base.Log.DebugTag(2474570u, string.Format(CultureInfo.InvariantCulture, "Setting Search ServerSequence version (guid '{0}') to BuildVersion '{1}'", new object[2]
			{
				BuildVersionGuid.ToString(),
				(value == null) ? "(null)" : value.ToString()
			}));
			SetVersion(BuildVersionGuid, value);
		}
	}

	Version IBuildVersioned.TargetBuildVersion
	{
		get
		{
			base.Log.DebugTag(2474571u, string.Format(CultureInfo.InvariantCulture, "Search ServerSequence returns TargetBuildVersion '{0}'", new object[1] { Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CurrentBuildVersion.ToString() }));
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CurrentBuildVersion;
		}
	}

	Version IBuildVersioned.MinSupportedBuildVersion => Microsoft.Search.Upgrade.Constant.OSearch2010RTMVersion;

	public override void PreUpgrade()
	{
		if (SPManager.Instance.Mode == Mode.InPlace)
		{
			base.Log.DebugTag(2474572u, string.Format(CultureInfo.InvariantCulture, "Ensuring that the Microsoft Search Server Windows service ('{0}') from the previous product version is disabled. This service should already have been stopped by PSC.", new object[1] { "OSearch" }));
			try
			{
				SPWindowsServiceInstance.Disable("OSearch");
			}
			catch (Win32Exception ex)
			{
				base.Log.DebugTag(2474573u, "Cannot disable/stop the old Microsoft Search Server Windows service. Ignoring error " + ex.ErrorCode + " in B2B scenarios.");
			}
		}
		SearchServiceInstance searchServiceInstance = SearchServiceInstance;
		if (searchServiceInstance != null)
		{
			base.Log.DebugTag(2474574u, string.Format(CultureInfo.InvariantCulture, "Microsoft Search Server service instance: Status = '{0}'", new object[1] { searchServiceInstance.Status.ToString() }));
			base.Log.DebugTag(2474575u, string.Format(CultureInfo.InvariantCulture, "Ensuring that the Microsoft Search Server Windows service ('{0}') is stopped", new object[1] { searchServiceInstance.Service.Name }));
			searchServiceInstance.Stop();
		}
		base.PreUpgrade();
	}

	public override void PostUpgrade()
	{
		SearchServiceInstance searchServiceInstance = SearchServiceInstance;
		if (searchServiceInstance == null)
		{
			base.Log.DebugTag(2474576u, "There's no Microsoft Search Server service instance on this server. Skipping post upgrade.");
		}
	}
}
