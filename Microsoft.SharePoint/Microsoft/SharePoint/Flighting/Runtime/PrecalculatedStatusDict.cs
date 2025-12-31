using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Search.Platform.Parallax;
using Microsoft.Search.Platform.Parallax.Dom;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Flighting.Runtime;

internal class PrecalculatedStatusDict
{
	private static object LockObject = new object();

	private static PrecalculatedStatusDict DictInstance;

	private VariantObjectStoreContainer Container;

	private Dictionary<string, FlightInfo> FlightInfoDict;

	private Dictionary<ExpFeatureId, IExpFeature> FeatureDict;

	private Dictionary<ExpFeatureId, bool> FeatureFarmOnlyFlagDict;

	private Dictionary<string, string> FarmContextDict;

	public static PrecalculatedStatusDict Instance
	{
		get
		{
			if (DictInstance == null)
			{
				throw new ArgumentException("DictInstance not initialized");
			}
			return DictInstance;
		}
	}

	private PrecalculatedStatusDict(VariantObjectStoreContainer container)
	{
		Container = container;
		FlightInfoDict = new Dictionary<string, FlightInfo>(StringComparer.OrdinalIgnoreCase);
		FeatureDict = new Dictionary<ExpFeatureId, IExpFeature>();
		FeatureFarmOnlyFlagDict = new Dictionary<ExpFeatureId, bool>();
		FarmContextDict = FlightContext.GetFarmContext();
		List<string> definedVariantNames = FlightHelper.GetDefinedVariantNames();
		VariantObjectStore currentSnapshot = Container.GetCurrentSnapshot();
		IStore dom = DomProvider.Default.GetDom(currentSnapshot);
		Array enumValues = typeof(ExpFeatureId).GetEnumValues();
		AddFarmContext(currentSnapshot, FarmContextDict);
		foreach (ExpFeatureId item in enumValues)
		{
			string nameById = ExpFeaturesLoader.GetNameById(item);
			IEnumerable<KeyValuePair<string, string>> variantFilters = FlightHelper.GetVariantFilters(dom, nameById);
			IEnumerable<KeyValuePair<string, string>> variantFilters2 = variantFilters.Where((KeyValuePair<string, string> filter) => definedVariantNames.Contains(filter.Key, StringComparer.OrdinalIgnoreCase));
			if (FlightHelper.HasOnlyFarmVariants(variantFilters2))
			{
				FeatureDict[item] = ResolveFeature(currentSnapshot, item);
				FeatureFarmOnlyFlagDict[item] = true;
			}
			else
			{
				FeatureDict[item] = null;
				FeatureFarmOnlyFlagDict[item] = false;
			}
		}
		LogInitialFeatures(FeatureDict);
		LogFeatureFarmOnlyFlags(FeatureFarmOnlyFlagDict);
	}

	public static void Initialize(VariantObjectStoreContainer container)
	{
		if (container == null)
		{
			throw new ArgumentNullException("container");
		}
		lock (LockObject)
		{
			if (DictInstance != null)
			{
				return;
			}
			try
			{
				DictInstance = new PrecalculatedStatusDict(container);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7935835u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} PrecalculatedStatusDict failed to initialize. Message: {1}. StackTrace: {2}", FlightHelper.GetCurrentAppDomain(), ex.Message, ex.StackTrace);
			}
		}
	}

	public FlightInfo GetFlightInfo(string flightName)
	{
		return GetFlightInfo(FlightInfoDict, flightName);
	}

	public T GetFeature<T>(ExpFeatureId featureId) where T : class
	{
		T val = null;
		IExpFeature expFeature = FeatureDict[featureId];
		if (expFeature != null)
		{
			val = expFeature as T;
			if (val == null)
			{
				ULS.SendTraceTag(7935836u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "PrecalculatedStatusDict GetFeature: Feature {0} returns '{1}' but cannot be converted to type {2}", featureId, FlightHelper.Serialize(expFeature), typeof(T).FullName);
			}
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(7935837u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "PrecalculatedStatusDict GetFeature: Feature {0} returns result '{1}'", featureId, FlightHelper.Serialize(val));
		}
		return val;
	}

	public void Refresh(List<string> flightNamesLoaded, List<string> flightNamesUnloaded)
	{
		if (flightNamesLoaded == null)
		{
			throw new ArgumentNullException("flightNamesLoaded");
		}
		if (flightNamesUnloaded == null)
		{
			throw new ArgumentNullException("flightNamesUnloaded");
		}
		try
		{
			Dictionary<string, string> farmContext = FlightContext.GetFarmContext();
			bool flag = FlightContext.IsFarmContextChanged(FarmContextDict, farmContext);
			if (!flightNamesLoaded.Any() && !flightNamesUnloaded.Any() && !flag)
			{
				ULS.SendTraceTag(7935838u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} PrecalculatedStatusDict refresh done with no action", FlightHelper.GetCurrentAppDomain());
				return;
			}
			ULS.SendTraceTag(7935839u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} PrecalculatedStatusDict before refresh: flightInfoCount={1} with farm context '{2}', isFarmContextChanged={3}", FlightHelper.GetCurrentAppDomain(), FlightInfoDict.Count(), FlightContext.GetContextString(FarmContextDict.ToArray()), flag);
			List<string> source = FlightInfoDict.Keys.ToList();
			List<string> list = source.Where((string name) => !flightNamesUnloaded.Contains(name, StringComparer.OrdinalIgnoreCase)).ToList();
			List<string> list2 = flightNamesLoaded;
			if (flag && list.Any())
			{
				list2 = list2.Union(list).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
				ULS.SendTraceTag(7935840u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} PrecalculatedStatusDict refresh: toally {1} flight(s) will be recalculated including {2} remaining flight(s)", FlightHelper.GetCurrentAppDomain(), list2.Count(), list.Count());
			}
			VariantObjectStore currentSnapshot = Container.GetCurrentSnapshot();
			AddFarmContext(currentSnapshot, farmContext);
			Dictionary<string, FlightInfo> dictionary = RefreshFlightInfoDict(FlightInfoDict, currentSnapshot, flightNamesUnloaded, list2);
			AddFlightStatusContext(currentSnapshot, dictionary.Values);
			List<string> affectedFlightNames = list2.Union(flightNamesUnloaded).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
			Dictionary<ExpFeatureId, IExpFeature> featureDict = RefreshFeatureDict(FeatureDict, currentSnapshot, affectedFlightNames, dictionary, FeatureFarmOnlyFlagDict);
			FlightInfoDict = dictionary;
			FeatureDict = featureDict;
			FarmContextDict = farmContext;
			ULS.SendTraceTag(7935841u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} PrecalculatedStatusDict after refresh: flightInfoCount={1} with farm context '{2}'", FlightHelper.GetCurrentAppDomain(), FlightInfoDict.Count(), FlightContext.GetContextString(FarmContextDict.ToArray()));
		}
		catch (Exception ex)
		{
			FlightInfoDict = new Dictionary<string, FlightInfo>(StringComparer.OrdinalIgnoreCase);
			FeatureDict = new Dictionary<ExpFeatureId, IExpFeature>();
			FarmContextDict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
			ULS.SendTraceTag(7935842u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} PrecalculatedStatusDict refresh failed, clean all precalculated results to fall back to normal calculation on demand. Message: {1}. StackTrace: {2}", FlightHelper.GetCurrentAppDomain(), ex.Message, ex.StackTrace);
		}
	}

	private static Dictionary<ExpFeatureId, IExpFeature> RefreshFeatureDict(Dictionary<ExpFeatureId, IExpFeature> oldFeatureDict, VariantObjectStore objectStore, List<string> affectedFlightNames, Dictionary<string, FlightInfo> newFlightInfoDict, Dictionary<ExpFeatureId, bool> featureFarmOnlyFlagDict)
	{
		if (!affectedFlightNames.Any())
		{
			return oldFeatureDict;
		}
		List<ExpFeatureId> affectedFeatureIds = GetAffectedFeatureIds(affectedFlightNames);
		if (!affectedFeatureIds.Any())
		{
			return oldFeatureDict;
		}
		ULS.SendTraceTag(7935843u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFeatureDict refresh: totally {1} feature(s) will be recalcuated", FlightHelper.GetCurrentAppDomain(), affectedFeatureIds.Count());
		Dictionary<ExpFeatureId, IExpFeature> dictionary = new Dictionary<ExpFeatureId, IExpFeature>();
		CopyDict(oldFeatureDict, dictionary);
		foreach (ExpFeatureId item in affectedFeatureIds)
		{
			RefreshFeature(dictionary, objectStore, newFlightInfoDict, featureFarmOnlyFlagDict, item);
		}
		return dictionary;
	}

	private static Dictionary<string, FlightInfo> RefreshFlightInfoDict(Dictionary<string, FlightInfo> oldFlightInfoDict, VariantObjectStore objectStore, List<string> flightNamesUnloaded, List<string> flightNamesToRecalculate)
	{
		Dictionary<string, FlightInfo> dictionary = new Dictionary<string, FlightInfo>(StringComparer.OrdinalIgnoreCase);
		CopyDict(oldFlightInfoDict, dictionary);
		if (flightNamesUnloaded.Any())
		{
			RemoveUnloadedFlights(dictionary, flightNamesUnloaded);
		}
		if (flightNamesToRecalculate.Any())
		{
			IStore dom = DomProvider.Default.GetDom(objectStore);
			foreach (string item in flightNamesToRecalculate)
			{
				RefreshFlightInfo(dictionary, objectStore, dom, item);
			}
		}
		return dictionary;
	}

	private static void RefreshFeature(Dictionary<ExpFeatureId, IExpFeature> featureDict, VariantObjectStore objectStore, Dictionary<string, FlightInfo> flightInfoDict, Dictionary<ExpFeatureId, bool> featureFarmOnlyFlagDict, ExpFeatureId featureId)
	{
		IExpFeature obj = featureDict[featureId];
		IExpFeature expFeature = null;
		try
		{
			_ = string.Empty;
			if (!featureFarmOnlyFlagDict[featureId])
			{
				ULS.SendTraceTag(7935872u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFeature on feature {1}: it cannot be precalculated because non-farm variants were configured", FlightHelper.GetCurrentAppDomain(), featureId);
			}
			else if (!AreDependentFlightsPrecalculated(flightInfoDict, featureId))
			{
				ULS.SendTraceTag(7935873u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFeature on feature {1}: it cannot be precalculated because not all its flights can be precalculated", FlightHelper.GetCurrentAppDomain(), featureId);
			}
			else
			{
				expFeature = ResolveFeature(objectStore, featureId);
			}
			featureDict[featureId] = expFeature;
			ULS.SendTraceTag(7935874u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFeature on feature {1}: '{2}' -> '{3}'", FlightHelper.GetCurrentAppDomain(), featureId, FlightHelper.Serialize(obj), FlightHelper.Serialize(expFeature));
		}
		catch (Exception ex)
		{
			expFeature = (featureDict[featureId] = null);
			ULS.SendTraceTag(7935875u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} RefreshFeature failed on feature {1}, reset: '{2}' -> '{3}'. Message: {4}. StackTrace: {5}", FlightHelper.GetCurrentAppDomain(), featureId, FlightHelper.Serialize(obj), FlightHelper.Serialize(expFeature), ex.Message, ex.StackTrace);
		}
	}

	private static bool AreDependentFlightsPrecalculated(Dictionary<string, FlightInfo> flightInfoDict, ExpFeatureId featureId)
	{
		List<string> flightNames = FeatureFlightMap.Instance.GetFlightNames(featureId);
		return flightNames.All((string name) => GetFlightInfo(flightInfoDict, name).Status != FlightStatus.Undefined);
	}

	private static void RefreshFlightInfo(Dictionary<string, FlightInfo> flightInfoDict, VariantObjectStore objectStore, IStore dom, string flightName)
	{
		FlightInfo obj = (flightInfoDict.ContainsKey(flightName) ? flightInfoDict[flightName] : null);
		FlightInfo flightInfo = null;
		try
		{
			string numberLine = string.Empty;
			FlightStatus status = FlightStatus.Undefined;
			string flightDataSourceName = FlightHelper.GetFlightDataSourceName(flightName);
			IEnumerable<KeyValuePair<string, string>> variantFilters = FlightHelper.GetVariantFilters(dom, flightDataSourceName);
			if (FlightHelper.HasOnlyFarmVariants(variantFilters))
			{
				status = CalculateFlightStatus(objectStore, flightDataSourceName, out numberLine);
			}
			else
			{
				ULS.SendTraceTag(7935876u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFlightInfo on flight {1}: it cannot be precalculated because non-farm variants were configured", FlightHelper.GetCurrentAppDomain(), flightName);
			}
			flightInfo = (flightInfoDict[flightName] = new FlightInfo(flightName, numberLine, status));
			ULS.SendTraceTag(7935877u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RefreshFlightInfo on flight {1}: '{2}' -> '{3}'", FlightHelper.GetCurrentAppDomain(), flightName, FlightHelper.Serialize(obj), FlightHelper.Serialize(flightInfo));
		}
		catch (Exception ex)
		{
			flightInfo = (flightInfoDict[flightName] = new FlightInfo(flightName, string.Empty, FlightStatus.Undefined));
			ULS.SendTraceTag(7935878u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} RefreshFlightInfo failed on flight {1}, reset: '{2}' -> '{3}'. Message: {4}. StackTrace: {5}", FlightHelper.GetCurrentAppDomain(), flightName, FlightHelper.Serialize(obj), FlightHelper.Serialize(flightInfo), ex.Message, ex.StackTrace);
		}
	}

	private static FlightInfo GetFlightInfo(Dictionary<string, FlightInfo> flightInfoDict, string flightName)
	{
		FlightInfo flightInfo = null;
		string empty = string.Empty;
		if (flightInfoDict.ContainsKey(flightName))
		{
			flightInfo = flightInfoDict[flightName];
			empty = "is found";
		}
		else
		{
			flightInfo = new FlightInfo(flightName, string.Empty, FlightStatus.Disabled);
			empty = "is not found so disabled";
		}
		if (!"StatusPrecalculation".Equals(flightName, StringComparison.OrdinalIgnoreCase) && ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(7935879u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "PrecalculatedStatusDict GetFlightInfo: Flight {0} {1} with info '{2}'", flightName, empty, FlightHelper.Serialize(flightInfo));
		}
		return flightInfo;
	}

	private static void AddFarmContext(VariantObjectStore objectStore, Dictionary<string, string> farmContextDict)
	{
		VariantContext variantContext = objectStore.DefaultContext;
		farmContextDict.ToList().ForEach(delegate(KeyValuePair<string, string> pair)
		{
			variantContext.AddVariantValue(pair.Key, pair.Value);
		});
		variantContext.AddVariantValue("uilanguage", "any");
	}

	private static void AddFlightStatusContext(VariantObjectStore objectStore, IEnumerable<FlightInfo> flightInfos)
	{
		List<FlightInfo> list = flightInfos.Where((FlightInfo info) => info.Status == FlightStatus.Active).ToList();
		VariantContext variantContext = objectStore.DefaultContext;
		list.ForEach(delegate(FlightInfo info)
		{
			variantContext.AddVariantValue(info.NumberLine, info.Name);
		});
	}

	private static FlightStatus CalculateFlightStatus(VariantObjectStore objectStore, string dataSourceName, out string numberLine)
	{
		FlightStatus flightStatus = FlightStatus.Undefined;
		numberLine = string.Empty;
		VariantObjectProvider resolvedObjectProvider = objectStore.GetResolvedObjectProvider(dataSourceName);
		IFlight value = resolvedObjectProvider.GetObjectsOfType<IFlight>().Single().Value;
		if (value.Enabled)
		{
			string rotate = value.Rotate;
			rotate = ((!string.IsNullOrWhiteSpace(rotate)) ? rotate.Trim() : "0%");
			if (string.Equals(rotate, "100%", StringComparison.OrdinalIgnoreCase) && !HasTimeRange(value))
			{
				flightStatus = FlightStatus.Active;
			}
			else if (string.Equals(rotate, "0%", StringComparison.OrdinalIgnoreCase) || string.Equals(rotate, "norotate", StringComparison.OrdinalIgnoreCase))
			{
				flightStatus = FlightStatus.Inactive;
			}
		}
		else
		{
			flightStatus = FlightStatus.Disabled;
		}
		if (flightStatus != FlightStatus.Undefined)
		{
			numberLine = value.NumberLine;
		}
		return flightStatus;
	}

	private static IExpFeature ResolveFeature(VariantObjectStore objectStore, ExpFeatureId featureId)
	{
		string nameById = ExpFeaturesLoader.GetNameById(featureId);
		VariantObjectProvider resolvedObjectProvider = objectStore.GetResolvedObjectProvider(nameById);
		IExpFeature value = resolvedObjectProvider.GetObjectsOfType<IExpFeature>().Single().Value;
		if (value == null)
		{
			throw new ArgumentException("resolved null feature object from variant config");
		}
		return value;
	}

	private static void RemoveUnloadedFlights(Dictionary<string, FlightInfo> flightInfoDict, List<string> flightNamesUnloaded)
	{
		if (!flightNamesUnloaded.Any())
		{
			return;
		}
		foreach (string item in flightNamesUnloaded)
		{
			string empty = string.Empty;
			if (flightInfoDict.ContainsKey(item))
			{
				FlightInfo obj = flightInfoDict[item];
				flightInfoDict.Remove(item);
				empty = $"is removed with old info '{FlightHelper.Serialize(obj)}' as it has been unloaded";
			}
			else
			{
				empty = "has no action because it should be removed but does not exist";
			}
			ULS.SendTraceTag(7935880u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} RemoveUnloadedFlights: flight {1} {2}", FlightHelper.GetCurrentAppDomain(), item, empty);
		}
	}

	private static void CopyDict<T1, T2>(Dictionary<T1, T2> source, Dictionary<T1, T2> dest)
	{
		source.ToList().ForEach(delegate(KeyValuePair<T1, T2> entry)
		{
			dest[entry.Key] = entry.Value;
		});
	}

	private static List<ExpFeatureId> GetAffectedFeatureIds(List<string> flightNames)
	{
		HashSet<ExpFeatureId> featureIds = new HashSet<ExpFeatureId>();
		flightNames.ForEach(delegate(string flightName)
		{
			featureIds.UnionWith(FeatureFlightMap.Instance.GetFeatureIds(flightName));
		});
		return featureIds.ToList();
	}

	private static bool HasTimeRange(IFlight flight)
	{
		if (!(flight.StartTimeUtc != default(DateTime)))
		{
			return flight is IFlightAB;
		}
		return true;
	}

	private static void LogInitialFeatures(Dictionary<ExpFeatureId, IExpFeature> initialFeatureDict)
	{
		IEnumerable<string> values = initialFeatureDict.Select((KeyValuePair<ExpFeatureId, IExpFeature> entry) => $"{entry.Key}:{FlightHelper.Serialize(entry.Value)}");
		FlightHelper.LogLongListToMultipleLines("InitialFeatures", values, ULSTraceLevel.Medium);
	}

	private static void LogFeatureFarmOnlyFlags(Dictionary<ExpFeatureId, bool> featureFarmOnlyFlagDict)
	{
		IEnumerable<string> values = featureFarmOnlyFlagDict.Select((KeyValuePair<ExpFeatureId, bool> entry) => $"{entry.Key}:{entry.Value}");
		FlightHelper.LogLongListToMultipleLines("FeatureFarmOnlyFlagDict", values, ULSTraceLevel.Medium);
	}
}
