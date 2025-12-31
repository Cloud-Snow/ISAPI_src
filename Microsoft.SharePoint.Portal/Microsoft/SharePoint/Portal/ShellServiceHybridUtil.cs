using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization.Json;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Online.BOX.Shell.Hybrid;

namespace Microsoft.SharePoint.Portal;

internal class ShellServiceHybridUtil
{
	private const string IDShellDocuments = "ShellDocuments";

	private const string IDDocuments = "Documents";

	private const string IDShellYammer = "ShellYammer";

	private const string IDYammer = "Yammer";

	private const string IDShellNewsfeed = "ShellNewsfeed";

	private const string IDNewsfeed = "Newsfeed";

	private const string IDShellSites = "ShellSites";

	private const string IDSites = "Sites";

	private const string defaultBackground = "#0072c6";

	private static bool TryParseJsonToObject<T>(out T obj, string json) where T : class
	{
		obj = null;
		if (string.IsNullOrEmpty(json))
		{
			ULS.SendTraceTag(16848597u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ShelllServiceHybridUtil.TryParseJsonToObject silently fails as json is null or empty");
			return false;
		}
		try
		{
			using MemoryStream memoryStream = new MemoryStream(Encoding.UTF8.GetBytes(json));
			DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(T));
			memoryStream.Position = 0L;
			obj = dataContractJsonSerializer.ReadObject(memoryStream) as T;
			if (obj == null)
			{
				ULS.SendTraceTag(16848598u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ShelllServiceHybridUtil.TryParseJsonToObject silently fails as the result is null, internalSuiteData '{0}'", json);
			}
			return obj != null;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(16848599u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ShelllServiceHybridUtil.TryParseJsonToObject silently fails to parse '{0}' {1}", json, ex);
			return false;
		}
	}

	internal static bool TryParseInternalSuiteData(out HybridInternalSuiteData suiteData, string internalSuiteData)
	{
		return TryParseJsonToObject<HybridInternalSuiteData>(out suiteData, internalSuiteData);
	}

	internal static bool TryParseNavBarDataHybridData(out NavBarDataHybrid navBarHybrid, string navBarDataStr)
	{
		return TryParseJsonToObject<NavBarDataHybrid>(out navBarHybrid, navBarDataStr);
	}

	internal static bool TryMergeHybridInternalSuiteNavData(out string result, string hybridInternalSuiteData, List<SuiteNavLink> source, int suiteVersion)
	{
		if (source == null || source.Count == 0)
		{
			result = hybridInternalSuiteData;
			return true;
		}
		int count = source.Count;
		result = string.Empty;
		if (!TryParseInternalSuiteData(out var suiteData, hybridInternalSuiteData))
		{
			return false;
		}
		if (!TryParseNavBarDataHybridData(out var navBarHybrid, suiteData.NavBarDataHybrid))
		{
			return false;
		}
		AppDataHybrid[] pinnedApps = navBarHybrid.PinnedApps;
		checked
		{
			AppDataHybrid[] array = new AppDataHybrid[pinnedApps.Length + count];
			for (int i = 0; i < count; i++)
			{
				AppDataHybrid appDataHybrid = new AppDataHybrid();
				appDataHybrid.Id = source[i].Id;
				appDataHybrid.Title = source[i].Text;
				appDataHybrid.LaunchFullUrl = source[i].Url;
				appDataHybrid.Size = AppTileSizeHybrid.Medium;
				appDataHybrid.BackgroundColor = "#0072c6";
				string id = appDataHybrid.Id;
				if (id.Equals("ShellDocuments", StringComparison.OrdinalIgnoreCase))
				{
					appDataHybrid.FontIconCss = "wf-o365-cloud";
					appDataHybrid.Id = "Documents";
				}
				else if (id.Equals("ShellYammer", StringComparison.OrdinalIgnoreCase))
				{
					appDataHybrid.FontIconCss = "wf-o365-yammerlogo";
					appDataHybrid.Id = "Yammer";
				}
				else if (id.Equals("ShellNewsfeed", StringComparison.OrdinalIgnoreCase))
				{
					appDataHybrid.FontIconCss = "wf-o365-newsfeed";
					appDataHybrid.Id = "Newsfeed";
				}
				else if (id.Equals("ShellSites", StringComparison.OrdinalIgnoreCase))
				{
					appDataHybrid.FontIconCss = "wf-o365-sharepointlogo";
					appDataHybrid.Id = "Sites";
				}
				array[i] = appDataHybrid;
			}
			for (int j = 0; j < pinnedApps.Length; j++)
			{
				array[j + count] = pinnedApps[j];
			}
			navBarHybrid.PinnedApps = array;
			result = SerializeAsBrowserFormat(navBarHybrid, suiteVersion);
			return result != null;
		}
	}

	private static string SerializeAsBrowserFormat(NavBarDataHybrid navBarData, int suiteVersion)
	{
		try
		{
			HybridSuiteData hybridSuiteData = new HybridSuiteData();
			hybridSuiteData.SPSuiteVersion = suiteVersion;
			hybridSuiteData.DoNotCache = false;
			hybridSuiteData.NavBarData = navBarData;
			using MemoryStream memoryStream = new MemoryStream();
			DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(HybridSuiteData));
			dataContractJsonSerializer.WriteObject(memoryStream, hybridSuiteData);
			memoryStream.Position = 0L;
			StreamReader streamReader = new StreamReader(memoryStream, Encoding.UTF8);
			return streamReader.ReadToEnd();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(16848600u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ShelllServiceHybridUtil.SerializeAsBrowserFormat silently ignored exception '{0}'", ex);
			return null;
		}
	}
}
