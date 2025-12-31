using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Web.Script.Serialization;
using Microsoft.Search.Platform.Parallax.Dom;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Instrumentation.DataContract;
using Microsoft.SharePoint.Instrumentation.Utilities;

namespace Microsoft.SharePoint.Flighting.Runtime;

internal static class FlightHelper
{
	public static bool IsFlightChanged(string flightName, long cachedGlobalVersion, long currentGlobalVersion)
	{
		if (currentGlobalVersion != -1 && currentGlobalVersion < cachedGlobalVersion)
		{
			ULS.SendTraceTag(6862232u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "{0} Possible Error: The global version of flight {1} is reduced from {2} to {3}", GetCurrentAppDomain(), flightName, cachedGlobalVersion, currentGlobalVersion);
		}
		if (currentGlobalVersion != -1)
		{
			return cachedGlobalVersion != currentGlobalVersion;
		}
		return true;
	}

	public static string GetFlightDataSourceName(string flightName)
	{
		if (string.IsNullOrWhiteSpace(flightName))
		{
			throw new ArgumentException("flightName is null or white space");
		}
		return "flight" + flightName;
	}

	public static string GetFlightName(string flightDataSourceName)
	{
		if (string.IsNullOrWhiteSpace(flightDataSourceName))
		{
			throw new ArgumentException("dataSourceName is null or white space");
		}
		return flightDataSourceName.Substring("flight".Length);
	}

	public static bool IsFlightDataSourceName(string dataSourceName)
	{
		if (string.IsNullOrWhiteSpace(dataSourceName))
		{
			throw new ArgumentException("dataSourceName is null or white space");
		}
		return dataSourceName.StartsWith("flight", StringComparison.OrdinalIgnoreCase);
	}

	public static void Validate(IFlight flight)
	{
		RotationHash rotationHash = RotationHash.CreateInstance(flight);
		string user = "user@microsoft.com";
		string siteSubscriptionId = Guid.NewGuid().ToString();
		string companyId = Guid.NewGuid().ToString();
		rotationHash.ShouldRotate(user, siteSubscriptionId, companyId);
	}

	public static void LogActiveFlight(ExpFeatureId featureId, IExpFeature feature)
	{
		if (feature is IExpFeatureToggle expFeatureToggle && !string.IsNullOrWhiteSpace(expFeatureToggle.ActiveFlight))
		{
			FlightingEvent e = new FlightingEvent(featureId.ToString(), expFeatureToggle.ActiveFlight);
			InstrumentationManager.LogToStream(e);
		}
	}

	public static string GetCurrentAppDomain()
	{
		AppDomain currentDomain = AppDomain.CurrentDomain;
		string text = currentDomain.FriendlyName;
		if (!string.IsNullOrWhiteSpace(text))
		{
			text = text.Replace("/", "_");
		}
		return $"[{currentDomain.Id},{text}]";
	}

	public static void LogLongListToMultipleLines(string header, IEnumerable<string> values, ULSTraceLevel level)
	{
		if (values == null || !values.Any() || !ULS.ShouldTrace(ULSCat.msoulscat_WSS_Flighting, level))
		{
			return;
		}
		List<string> list = new List<string>();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string value in values)
		{
			if (stringBuilder.Length + value.Length > 700 && stringBuilder.Length > 0)
			{
				list.Add(stringBuilder.ToString().Trim(" ".ToCharArray()));
				stringBuilder.Clear();
			}
			stringBuilder.Append(value + " ");
		}
		list.Add(stringBuilder.ToString().Trim(" ".ToCharArray()));
		for (int i = 0; i < list.Count; i++)
		{
			ULS.SendTraceTag(6845271u, ULSCat.msoulscat_WSS_Flighting, level, "{0} {1} ({2}/{3}): {4}", GetCurrentAppDomain(), header, i + 1, list.Count, list[i]);
		}
	}

	public static bool IsPerfImprovementEnabled()
	{
		FlightInfo flightInfo = PrecalculatedStatusDict.Instance.GetFlightInfo("StatusPrecalculation");
		if (flightInfo != null)
		{
			return flightInfo.Status == FlightStatus.Active;
		}
		return false;
	}

	public static bool HasOnlyFarmVariants(IEnumerable<KeyValuePair<string, string>> variantFilters)
	{
		if (variantFilters == null)
		{
			throw new ArgumentNullException("variantFilters");
		}
		return variantFilters.All((KeyValuePair<string, string> filter) => filter.Key.Equals("farm", StringComparison.OrdinalIgnoreCase) || filter.Key.Equals("farmlabel", StringComparison.OrdinalIgnoreCase) || (filter.Key.Equals("uilanguage", StringComparison.OrdinalIgnoreCase) && filter.Value.Equals("any", StringComparison.OrdinalIgnoreCase)));
	}

	public static IEnumerable<KeyValuePair<string, string>> GetVariantFilters(IStore dom, string dataSourceName)
	{
		if (dom == null)
		{
			throw new ArgumentNullException("dom");
		}
		IDataSource dataSource = dom.DataSources.Where((IDataSource ds) => ds.Name.Equals(dataSourceName, StringComparison.OrdinalIgnoreCase)).Single();
		return dataSource.VariantFilters;
	}

	public static List<string> GetDefinedVariantNames()
	{
		FieldInfo[] fields = typeof(VariantType).GetFields();
		return fields.Select((FieldInfo field) => field.GetRawConstantValue().ToString()).ToList();
	}

	public static string Serialize(object obj)
	{
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		return javaScriptSerializer.Serialize(obj);
	}
}
