using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Flighting.Runtime;

[Guid("959520A4-751A-4CEA-B3D4-B1B138708526")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPFlightGlobalVersion : SPPersistedObject
{
	private const string ObjectName = "SPFlightGlobalVersion";

	[Persisted]
	private long highestGlobalVersion;

	public long HighestGlobalVersion
	{
		get
		{
			return highestGlobalVersion;
		}
		private set
		{
			highestGlobalVersion = value;
		}
	}

	public SPFlightGlobalVersion()
	{
	}

	internal SPFlightGlobalVersion(string name, SPPersistedObject parent, Guid id)
		: base(name, parent, id)
	{
	}

	internal static SPFlightGlobalVersion SetHighestGlobalVersion(long highestGlobalVersion)
	{
		SPFlightGlobalVersion instanceForce = GetInstanceForce();
		if (instanceForce.HighestGlobalVersion != highestGlobalVersion)
		{
			instanceForce.HighestGlobalVersion = highestGlobalVersion;
			instanceForce.Update();
		}
		ULS.SendTraceTag(3989888u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "Flights with global version up to {0} (inclusive) have been deployed into configDB", highestGlobalVersion);
		return instanceForce;
	}

	internal static long GetHighestGlobalVersion()
	{
		SPFlightGlobalVersion instance = GetInstance();
		if (instance != null)
		{
			return instance.HighestGlobalVersion;
		}
		return -1L;
	}

	internal static SPFlightGlobalVersion GetInstance()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException("Operation failed.  The local farm cannot be found.");
		}
		return local.GetChild<SPFlightGlobalVersion>("SPFlightGlobalVersion");
	}

	internal static SPFlightGlobalVersion GetInstanceForce()
	{
		SPFlightGlobalVersion sPFlightGlobalVersion = GetInstance();
		if (sPFlightGlobalVersion == null)
		{
			SPFarm local = SPFarm.Local;
			if (local == null)
			{
				throw new InvalidOperationException("Operation failed.  The local farm cannot be found.");
			}
			sPFlightGlobalVersion = new SPFlightGlobalVersion("SPFlightGlobalVersion", local, Guid.NewGuid());
			sPFlightGlobalVersion.HighestGlobalVersion = -1L;
			sPFlightGlobalVersion.Update();
		}
		return sPFlightGlobalVersion;
	}
}
