using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Search.Platform.Parallax;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Flighting.Runtime;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class VariantConfigurationSnapshotOnline : VariantConfigurationSnapshot
{
	private object _snippetLock = new object();

	private VariantObjectStore ObjectStore;

	private string User;

	private string SiteSubscriptionId;

	private string CompanyId;

	private HashSet<string> LoadedFlightDataSourceNameSet;

	private ConcurrentDictionary<ExpFeatureId, IExpFeature> RequestedExpFeatures;

	internal override string SnippetForJavaScript
	{
		get
		{
			EnsureClientSnippet();
			return _snippetForJavaScript ?? string.Empty;
		}
	}

	internal override string ClientSnippet
	{
		get
		{
			EnsureClientSnippet();
			return _clientSnippet ?? string.Empty;
		}
	}

	internal override int[] ClientVector
	{
		get
		{
			EnsureClientSnippet();
			return _vector;
		}
	}

	private void EnsureClientSnippet()
	{
		try
		{
			if (_clientSnippet != null)
			{
				return;
			}
			lock (_snippetLock)
			{
				if (_clientSnippet == null)
				{
					GenerateClientSnippet();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836498u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get client script due to exception. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
	}

	internal VariantConfigurationSnapshotOnline()
	{
	}

	internal VariantConfigurationSnapshotOnline(VariantObjectStore store, KeyValuePair<string, string>[] context)
	{
		if (store == null)
		{
			throw new ArgumentNullException("store");
		}
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ObjectStore = store;
		AssignedFlights = new ConcurrentDictionary<string, SPAssignedFlight>(StringComparer.OrdinalIgnoreCase);
		RequestedExpFeatures = new ConcurrentDictionary<ExpFeatureId, IExpFeature>();
		IEnumerable<string> collection = ObjectStore.DataSourceNames.Where((string dataSourceName) => FlightHelper.IsFlightDataSourceName(dataSourceName));
		LoadedFlightDataSourceNameSet = new HashSet<string>(collection, StringComparer.OrdinalIgnoreCase);
		string name = $"Online: {FlightHelper.GetCurrentAppDomain()} Flighting: Creating variant configuration snapshot";
		using (new SPMonitoredScope(name))
		{
			string contextString = FlightContext.GetContextString(context);
			ULS.SendTraceTag(6836499u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Online: {0} Creating variant configuration snapshot with context: {1}", FlightHelper.GetCurrentAppDomain(), contextString);
			User = FlightContext.GetValue(context, "user");
			SiteSubscriptionId = FlightContext.GetValue(context, "tenant");
			CompanyId = FlightContext.GetValue(context, "CompanyId");
			if (string.IsNullOrWhiteSpace(CompanyId))
			{
				CompanyId = SiteSubscriptionId;
			}
			AddVariantContextValues(context);
		}
	}

	public override T GetExpFeature<T>(ExpFeatureId id, params KeyValuePair<string, string>[] extraContext)
	{
		try
		{
			if (FlightHelper.IsPerfImprovementEnabled())
			{
				T feature = PrecalculatedStatusDict.Instance.GetFeature<T>(id);
				if (feature != null)
				{
					return feature;
				}
			}
			string nameById = ExpFeaturesLoader.GetNameById(id);
			_ = string.Empty;
			if (extraContext == null || extraContext.Length == 0)
			{
				ULS.SendTraceTag(6836500u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Requested feature {0} with no extra context. Cache will be used.", nameById);
				return GetFeatureWithCache<T>(id, nameById);
			}
			string contextString = FlightContext.GetContextString(extraContext);
			ULS.SendTraceTag(6836501u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Requested feature {0} with extra context: {1}. Cache will not be used", nameById, contextString);
			return GetFeatureWithoutCache<T>(id, nameById, extraContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836502u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get feature {0} due to exception. Message: {1}\tStackTrace: {2}", id, ex.Message, ex.StackTrace);
		}
		return null;
	}

	public override void AssignAllFlights()
	{
		try
		{
			foreach (string item in LoadedFlightDataSourceNameSet)
			{
				AssignFlight(item);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836503u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to assign all flights due to exception. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
	}

	private T GetFeatureWithCache<T>(ExpFeatureId id, string featureName) where T : class, IExpFeature
	{
		T val = null;
		IExpFeature value = null;
		if (RequestedExpFeatures.TryGetValue(id, out value))
		{
			if (value == null)
			{
				string message = $"Feature {id} returned null from cache";
				throw new SystemException(message);
			}
			if (!(value is T val2))
			{
				ULS.SendTraceTag(6836504u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Feature {0} requests type {1} but got {2} from cache. Make sure the meta type in feature configuration is set to the requested type", id, typeof(T).FullName, value.GetType().FullName);
				return null;
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(8185542u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Requested ExpFeature retrieved from cache: {0}", FlightHelper.Serialize(val2));
			}
			return val2;
		}
		EnsureFlightsAssigned(id);
		VariantObjectProvider resolvedObjectProvider = ObjectStore.GetResolvedObjectProvider(featureName);
		val = resolvedObjectProvider.GetObject<T>(featureName);
		if (val == null)
		{
			ULS.SendTraceTag(6836505u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Feature {0} returned null from variant object provider. Make sure the meta type in feature configuraion is set to the requested type: {1}", id, typeof(T).GetType().FullName);
			return null;
		}
		RequestedExpFeatures[id] = val;
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(8185543u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Requested ExpFeature added to cache: {0}", FlightHelper.Serialize(val));
		}
		FlightHelper.LogActiveFlight(id, val);
		return val;
	}

	private T GetFeatureWithoutCache<T>(ExpFeatureId id, string featureName, KeyValuePair<string, string>[] extraContext) where T : class, IExpFeature
	{
		VariantContext variantContext = ObjectStore.DefaultContext.Clone();
		OverrideExistingVariants(variantContext, extraContext);
		EnsureFlightsAssigned(id, variantContext);
		VariantObjectProvider resolvedObjectProvider = ObjectStore.GetResolvedObjectProvider(featureName, variantContext);
		T val = resolvedObjectProvider.GetObject<T>(featureName);
		if (val == null)
		{
			ULS.SendTraceTag(6836506u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Feature {0} returned null from variant object provider with extra context. Make sure the meta type in feature configuraion is set to the requested type: {1}", id, typeof(T).GetType().FullName);
			return null;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(8185544u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Requested ExpFeature with extra context: {0}", FlightHelper.Serialize(val));
		}
		FlightHelper.LogActiveFlight(id, val);
		return val;
	}

	private static void OverrideExistingVariants(VariantContext variantContext, KeyValuePair<string, string>[] extraContext)
	{
		string[] variantNames = variantContext.GetVariantNames();
		IEnumerable<string> second = extraContext.Select((KeyValuePair<string, string> pair) => pair.Key);
		IEnumerable<string> enumerable = variantNames.Intersect(second, StringComparer.OrdinalIgnoreCase);
		foreach (string item in enumerable)
		{
			variantContext.RemoveVariant(item);
		}
		for (int num = 0; num < extraContext.Length; num++)
		{
			KeyValuePair<string, string> keyValuePair = extraContext[num];
			variantContext.AddVariantValue(keyValuePair.Key, keyValuePair.Value);
		}
	}

	private void AddVariantContextValues(KeyValuePair<string, string>[] keyValuePairs)
	{
		for (int i = 0; i < keyValuePairs.Length; i++)
		{
			KeyValuePair<string, string> keyValuePair = keyValuePairs[i];
			string variantName = AdditionalContextKey.GetVariantName(keyValuePair.Key);
			string value = keyValuePair.Value;
			ObjectStore.DefaultContext.AddVariantValue(variantName, value);
		}
	}

	private void EnsureFlightsAssigned(ExpFeatureId id, VariantContext tempVariantContext = null)
	{
		List<string> flightNames = FeatureFlightMap.Instance.GetFlightNames(id);
		List<string> list = null;
		List<string> assignedFlightNames = AssignedFlights.Keys.ToList();
		if (tempVariantContext != null)
		{
			ULS.SendTraceTag(6836507u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "EnsureFlightsAssigned for feature {0} has temporary variant context, all previously assigned flights will be re-assigned if necessary but result won't be cached: {1}", id, string.Join(",", assignedFlightNames));
			list = flightNames;
		}
		else
		{
			list = flightNames.Where((string name) => !assignedFlightNames.Contains(name, StringComparer.OrdinalIgnoreCase)).ToList();
		}
		ULS.SendTraceTag(6836508u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "EnsureFlightsAssigned for feature {0}: user = {1}\tsiteSubscriptionId = {2}\tcompanyId = {3}\tflightNames = {4}\tflightNamesToAssign = {5}", id, User, SiteSubscriptionId, CompanyId, string.Join(",", flightNames), string.Join(",", list));
		foreach (string item in list)
		{
			string flightDataSourceName = FlightHelper.GetFlightDataSourceName(item);
			if (!LoadedFlightDataSourceNameSet.Contains(flightDataSourceName))
			{
				ULS.SendTraceTag(6836509u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "{0} Data source {1} was not loaded, ignore. Totally {2} data sources in variant configuration store", FlightHelper.GetCurrentAppDomain(), flightDataSourceName, LoadedFlightDataSourceNameSet.Count);
			}
			else
			{
				AssignFlight(flightDataSourceName, tempVariantContext);
			}
		}
	}

	private void AssignFlight(string dataSourceName, VariantContext tempVariantContext = null)
	{
		string flightName = FlightHelper.GetFlightName(dataSourceName);
		string numberLine = string.Empty;
		FlightStatus flightStatus = FlightStatus.Undefined;
		if (FlightHelper.IsPerfImprovementEnabled())
		{
			FlightInfo flightInfo = PrecalculatedStatusDict.Instance.GetFlightInfo(flightName);
			if (flightInfo != null)
			{
				numberLine = flightInfo.NumberLine;
				flightStatus = flightInfo.Status;
			}
		}
		if (flightStatus == FlightStatus.Undefined)
		{
			flightStatus = CalculateFlightStatus(dataSourceName, tempVariantContext, out numberLine);
		}
		if (flightStatus == FlightStatus.Active)
		{
			if (tempVariantContext != null)
			{
				tempVariantContext.AddVariantValue(numberLine, flightName);
			}
			else
			{
				ObjectStore.DefaultContext.AddVariantValue(numberLine, flightName);
			}
		}
		if (tempVariantContext == null)
		{
			AssignedFlights[flightName] = new SPAssignedFlight(numberLine, flightName, flightStatus);
		}
		ULS.SendTraceTag(6836512u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Flight {0}:{1} is assigned status {2}", numberLine, flightName, flightStatus);
	}

	private FlightStatus CalculateFlightStatus(string dataSourceName, VariantContext tempVariantContext, out string numberLine)
	{
		numberLine = string.Empty;
		VariantObjectProvider variantObjectProvider = ((tempVariantContext == null) ? ObjectStore.GetResolvedObjectProvider(dataSourceName) : ObjectStore.GetResolvedObjectProvider(dataSourceName, tempVariantContext));
		if (variantObjectProvider == null)
		{
			ULS.SendTraceTag(6836510u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Data source {0} get null provider, ignore", dataSourceName);
			return FlightStatus.Undefined;
		}
		List<IFlight> list = variantObjectProvider.GetObjectsOfType<IFlight>().Values.ToList();
		if (list.Count != 1)
		{
			ULS.SendTraceTag(6836511u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Data source {0} returned {1} flight objects, ignore: {2}", dataSourceName, list.Count, string.Join(",", list.Select((IFlight f) => f.Name)));
			return FlightStatus.Undefined;
		}
		FlightStatus flightStatus = FlightStatus.Undefined;
		IFlight flight = list.First();
		if (flight.Enabled)
		{
			RotationHash rotationHash = RotationHash.CreateInstance(flight);
			flightStatus = (rotationHash.ShouldRotate(User, SiteSubscriptionId, CompanyId) ? FlightStatus.Active : FlightStatus.Inactive);
		}
		else
		{
			flightStatus = FlightStatus.Disabled;
		}
		numberLine = flight.NumberLine;
		return flightStatus;
	}
}
