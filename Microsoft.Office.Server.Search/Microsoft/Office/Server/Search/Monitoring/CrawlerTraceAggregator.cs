using System;
using System.Collections.Generic;
using System.Diagnostics.Events;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal abstract class CrawlerTraceAggregator<TBuffer> : Microsoft.Office.Server.Search.Monitoring.TraceAggregator<MicrosoftSharePointProductsSharePointServerSearchTraceEventParser, TBuffer> where TBuffer : DataBuffer, new()
{
	private Dictionary<string, Guid> searchAppNameToIdMap;

	private Dictionary<string, string> appGuidToNameMap;

	private Dictionary<string, string> contentSourceIDToNameMap;

	public CrawlerTraceAggregator()
	{
		searchAppNameToIdMap = new Dictionary<string, Guid>();
		appGuidToNameMap = new Dictionary<string, string>();
		contentSourceIDToNameMap = new Dictionary<string, string>();
	}

	public Guid GetSearchApplicationIdFromName(string searchAppName)
	{
		lock (searchAppNameToIdMap)
		{
			Guid value = Guid.Empty;
			if (!searchAppNameToIdMap.TryGetValue(searchAppName, out value))
			{
				SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(searchAppName);
				if (applicationByName != null)
				{
					value = applicationByName.Id;
					searchAppNameToIdMap[searchAppName] = value;
				}
			}
			return value;
		}
	}

	public string GetAppGuidToNameMap(string applicationGuidAsString)
	{
		if (!appGuidToNameMap.TryGetValue(applicationGuidAsString, out var value))
		{
			SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(applicationGuidAsString);
			if (applicationByName != null)
			{
				value = applicationByName.Name;
				appGuidToNameMap[applicationGuidAsString] = value;
			}
		}
		return value;
	}

	public string GetContentSourceNameFromID(string strAppGuid, int contentSourceID)
	{
		string value = "";
		string key = strAppGuid + contentSourceID;
		try
		{
			if (!contentSourceIDToNameMap.TryGetValue(key, out value))
			{
				SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(strAppGuid);
				if (applicationByName != null)
				{
					value = applicationByName.GetContentSourceNameFromID(contentSourceID);
					contentSourceIDToNameMap[key] = value;
				}
			}
		}
		catch (Exception)
		{
			value = "DeletedContentSource_ID_" + contentSourceID;
			contentSourceIDToNameMap[key] = value;
		}
		return value;
	}
}
