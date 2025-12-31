using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Search.Platform.Parallax;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Flighting.Runtime;

[Guid("1FB13180-524D-47F5-A45F-7D05DE481A57")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPFlight : SPPersistedObject
{
	[Persisted]
	private string configuration;

	[Persisted]
	private long m_globalVersion;

	internal static SPFlightCollection Flights
	{
		get
		{
			SPFarm local = SPFarm.Local;
			if (local == null)
			{
				throw new InvalidOperationException("Operation failed.  The local farm cannot be found.");
			}
			return new SPFlightCollection(local);
		}
	}

	internal static SPFlight FlightWithMaxVersion
	{
		get
		{
			SPFlightCollection flights = Flights;
			if (flights != null && Flights.Count() > 0)
			{
				return flights.OrderByDescending((SPFlight flight) => flight.GlobalVersion).First();
			}
			return null;
		}
	}

	public string Configuration
	{
		get
		{
			return configuration;
		}
		private set
		{
			configuration = value;
		}
	}

	public long GlobalVersion
	{
		get
		{
			return m_globalVersion;
		}
		private set
		{
			m_globalVersion = value;
		}
	}

	public DateTime LastUpdatedTime => base.LastUpdateInfo.Time;

	public SPFlight()
	{
	}

	internal SPFlight(string name, SPPersistedObject parent, Guid id)
		: base(name, parent, id)
	{
	}

	internal static SPFlight SetFlight(string configuration, long? globalVersion = null)
	{
		if (string.IsNullOrWhiteSpace(configuration))
		{
			throw new InvalidOperationException("Operation failed. Configuration cannot be empty.");
		}
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException("Operation failed. The local farm cannot be found.");
		}
		string flightName = GetFlightName(configuration);
		SPFlight flight = local.GetChild<SPFlight>(flightName);
		if (flight == null)
		{
			ULS.SendTraceTag(6862235u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} SPFlight object for {1} does not exist, create one", FlightHelper.GetCurrentAppDomain(), flightName);
			flight = new SPFlight(flightName, local, Guid.NewGuid());
		}
		else
		{
			ULS.SendTraceTag(6862236u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} SPFlight object for {1} already exists: globalVersion = {2}, configuration = {3}", FlightHelper.GetCurrentAppDomain(), flightName, flight.GlobalVersion, flight.Configuration);
			if (globalVersion.HasValue && globalVersion != -1 && globalVersion <= flight.GlobalVersion)
			{
				ULS.SendTraceTag(6862237u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "{0} Possible Error: Try to set flight {1} to a global version ({2}) less than or equal to its current global version ({3})", FlightHelper.GetCurrentAppDomain(), flightName, globalVersion, flight.GlobalVersion);
			}
		}
		flight.RunWithConcurrencyRetries(delegate
		{
			long highestGlobalVersion = SPFlightGlobalVersion.GetHighestGlobalVersion();
			ULS.SendTraceTag(6862233u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Set flight {1}: globalVersion = {2}, highestGlobalVersion = {3}, configuration = {4}", FlightHelper.GetCurrentAppDomain(), flightName, globalVersion.HasValue ? globalVersion.ToString() : "null (-1 will be used)", highestGlobalVersion, configuration);
			if (globalVersion.HasValue && globalVersion != -1 && globalVersion <= highestGlobalVersion)
			{
				ULS.SendTraceTag(6862234u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "{0} Possible Error: Try to set flight {1} to a global version ({2}) less than or equal to the current highest global version ({3})", FlightHelper.GetCurrentAppDomain(), flightName, globalVersion, highestGlobalVersion);
			}
			flight.Configuration = configuration;
			flight.GlobalVersion = (globalVersion.HasValue ? globalVersion.Value : (-1));
			flight.Update();
			if (flight.GlobalVersion > highestGlobalVersion)
			{
				SPFlightGlobalVersion.SetHighestGlobalVersion(flight.GlobalVersion);
				ULS.SendTraceTag(6862238u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Setting flight {1} increased the highest global version from {2} to {3}", FlightHelper.GetCurrentAppDomain(), flightName, highestGlobalVersion, flight.GlobalVersion);
			}
			else
			{
				ULS.SendTraceTag(6862239u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Setting flight {1} (globalVersion:{2}) did not increase the highest global version ({3})", FlightHelper.GetCurrentAppDomain(), flightName, flight.GlobalVersion, highestGlobalVersion);
			}
		});
		return flight;
	}

	private static string GetFlightName(string configuration)
	{
		VariantObjectStoreContainer variantObjectStoreContainer = VariantObjectStoreContainerFactory.Default.Create();
		variantObjectStoreContainer.RegisterDataLoader(new StringDataLoader("SPFlight.GetFlightName(configuration)", configuration));
		IDictionary<string, IFlight> objectsOfType = variantObjectStoreContainer.GetCurrentSnapshot().GetResolvedObjectProvider("SPFlight.GetFlightName(configuration)").GetObjectsOfType<IFlight>();
		if (objectsOfType.Count != 1)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Configuration file must contain one section of type IFlight (found {0})", new object[1] { objectsOfType.Count }));
		}
		IFlight value = objectsOfType.First().Value;
		FlightHelper.Validate(value);
		return value.Name;
	}

	internal static void RemoveFlight(string flightName, long? globalVersion = null)
	{
		if (globalVersion.HasValue && SPFlightGlobalVersion.GetHighestGlobalVersion() < globalVersion)
		{
			SPFlightGlobalVersion.SetHighestGlobalVersion(globalVersion.Value);
		}
		SPFlight flight = GetFlight(flightName);
		if (flight != null)
		{
			flight.Delete();
		}
	}

	internal static SPFlight GetFlight(string flightName)
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException("Operation failed.  The local farm cannot be found.");
		}
		return local.GetChild<SPFlight>(flightName);
	}
}
