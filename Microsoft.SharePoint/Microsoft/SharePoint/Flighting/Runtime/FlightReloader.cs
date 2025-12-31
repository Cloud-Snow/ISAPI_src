using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Search.Platform.Parallax;
using Microsoft.Search.Platform.Parallax.DataLoad;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Flighting.Runtime;

internal class FlightReloader : ReloadableDataLoader
{
	private VariantObjectStoreContainer Container;

	private Dictionary<string, long> CachedGlobalVersionDict;

	private Dictionary<string, string> FlightContentDictToLoad;

	private List<string> FlightNamesToUnload;

	internal FlightReloader(VariantObjectStoreContainer container)
	{
		Container = container;
		CachedGlobalVersionDict = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
	}

	public override void Reload()
	{
		string text = $"{FlightHelper.GetCurrentAppDomain()} (Re)loading flight configuration from db";
		using (new SPMonitoredScope(text))
		{
			ULS.SendTraceTag(6391629u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, text);
			List<SPFlight> list = SPFlight.Flights.ToList();
			Dictionary<string, SPFlight> currentFlightDict = new Dictionary<string, SPFlight>(StringComparer.OrdinalIgnoreCase);
			list.ForEach(delegate(SPFlight flight)
			{
				currentFlightDict[flight.Name] = flight;
			});
			CheckFlightChanges(currentFlightDict, out FlightContentDictToLoad, out FlightNamesToUnload);
			List<string> source = FlightContentDictToLoad.Keys.Union(FlightNamesToUnload).ToList();
			if (source.Any())
			{
				List<string> affectedDataSources = source.Select((string flightName) => FlightHelper.GetFlightDataSourceName(flightName)).ToList();
				ExecuteTransaction(RefreshDataSourceProc, affectedDataSources);
				CacheCurrentGlobalVersions(currentFlightDict);
				PrecalculatedStatusDict.Instance.Refresh(FlightContentDictToLoad.Keys.ToList(), FlightNamesToUnload);
			}
			else
			{
				ULS.SendTraceTag(6845272u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "{0} No changed flights found while highest global version indicated change. It might be normal in very rare race conditions when the previous refresh cycle refreshed more than the highest global version indicated, i.e. flight update occurred after the highest global version is read but before refresh finishes", FlightHelper.GetCurrentAppDomain());
				List<string> values = CachedGlobalVersionDict.Select((KeyValuePair<string, long> pair) => $"{pair.Key}:{pair.Value}").ToList();
				FlightHelper.LogLongListToMultipleLines("Dump cached global versions", values, ULSTraceLevel.High);
			}
		}
	}

	protected override void OnInitialized()
	{
		base.OnInitialized();
	}

	private TransactionResult RefreshDataSourceProc(TransactionContext context)
	{
		foreach (string item in FlightNamesToUnload)
		{
			try
			{
				string flightDataSourceName = FlightHelper.GetFlightDataSourceName(item);
				context.UnloadDataSource(flightDataSourceName);
			}
			catch (DataSourceLoadException ex)
			{
				ULS.SendTraceTag(6391630u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} Failed to unload flight {1} due to exception. Message: {2}\tStackTrace: {3}", FlightHelper.GetCurrentAppDomain(), item, ex.Message, ex.StackTrace);
			}
		}
		foreach (KeyValuePair<string, string> item2 in FlightContentDictToLoad)
		{
			string key = item2.Key;
			try
			{
				string flightDataSourceName2 = FlightHelper.GetFlightDataSourceName(key);
				string configContent = item2.Value;
				Func<TextReader> contentAccessor = () => new StringReader(configContent);
				context.LoadDataSource(flightDataSourceName2, contentAccessor);
			}
			catch (DataSourceLoadException ex2)
			{
				ULS.SendTraceTag(6391631u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} Failed to (re)load flight {1} due to exception. Message: {2}. StackTrace: {3}", FlightHelper.GetCurrentAppDomain(), key, ex2.Message, ex2.StackTrace);
			}
		}
		return TransactionResult.Commit;
	}

	private void CheckFlightChanges(Dictionary<string, SPFlight> currentFlightDict, out Dictionary<string, string> flightContentDictToLoad, out List<string> flightNamesToUnload)
	{
		flightContentDictToLoad = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
		flightNamesToUnload = new List<string>();
		List<string> list = Container.GetCurrentSnapshot().DataSourceNames.ToList();
		List<string> list2 = list.Where((string name) => FlightHelper.IsFlightDataSourceName(name)).ToList();
		List<string> collection = list2.Select((string dataSourceName) => FlightHelper.GetFlightName(dataSourceName)).ToList();
		HashSet<string> hashSet = new HashSet<string>(collection, StringComparer.OrdinalIgnoreCase);
		List<string> collection2 = currentFlightDict.Keys.ToList();
		HashSet<string> second = new HashSet<string>(collection2, StringComparer.OrdinalIgnoreCase);
		List<string> list3 = hashSet.Union(second, StringComparer.OrdinalIgnoreCase).ToList();
		foreach (string item in list3)
		{
			bool flag = hashSet.Contains(item, StringComparer.OrdinalIgnoreCase);
			bool flag2 = currentFlightDict.ContainsKey(item);
			bool flag3 = CachedGlobalVersionDict.ContainsKey(item);
			SPFlight sPFlight = (flag2 ? currentFlightDict[item] : null);
			long cachedGlobalVersion = (flag3 ? CachedGlobalVersionDict[item] : (-1));
			if (flag && !flag2)
			{
				flightNamesToUnload.Add(item);
			}
			else if (flag2 && (!flag || !flag3 || FlightHelper.IsFlightChanged(item, cachedGlobalVersion, sPFlight.GlobalVersion)))
			{
				flightContentDictToLoad[item] = sPFlight.Configuration;
			}
		}
		LogActionPlan(currentFlightDict.Count, list.Count, list2.Count, flightContentDictToLoad.Keys.ToList(), flightNamesToUnload);
	}

	private void LogActionPlan(int totalFlightsInDb, int totalLoadedDatasources, int totalLoadedFlights, List<string> flightNamesToLoad, List<string> flightNamesToUnload)
	{
		ULS.SendTraceTag(6845273u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} totalFlightsInCache = {1} totalFlightsInDb = {2}, totalLoadedDatasources = {3}, totalLoadedFlights = {4}, flightsTo(Re)load = {5}, flightsToUnload = {6}", FlightHelper.GetCurrentAppDomain(), CachedGlobalVersionDict.Count(), totalFlightsInDb, totalLoadedDatasources, totalLoadedFlights, flightNamesToLoad.Count, flightNamesToUnload.Count);
		FlightHelper.LogLongListToMultipleLines("Flights to (re)load", flightNamesToLoad, ULSTraceLevel.Medium);
		FlightHelper.LogLongListToMultipleLines("Flights to unload", flightNamesToUnload, ULSTraceLevel.Medium);
	}

	private void CacheCurrentGlobalVersions(Dictionary<string, SPFlight> currentFlightDict)
	{
		Dictionary<string, long> cachedGlobalVersionDict = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
		currentFlightDict.ToList().ForEach(delegate(KeyValuePair<string, SPFlight> pair)
		{
			cachedGlobalVersionDict[pair.Key] = pair.Value.GlobalVersion;
		});
		CachedGlobalVersionDict = cachedGlobalVersionDict;
	}
}
