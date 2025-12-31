using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.Office.Server.Search.Connector.BDC;

public class SynchronizationCookieContainer
{
	private Dictionary<string, SynchronizationCookie> syncCookieMap;

	public SynchronizationCookie[] Cookies
	{
		get
		{
			List<SynchronizationCookie> list = new List<SynchronizationCookie>();
			foreach (KeyValuePair<string, SynchronizationCookie> item in syncCookieMap)
			{
				list.Add(item.Value);
			}
			return list.ToArray();
		}
		set
		{
			syncCookieMap.Clear();
			if (value != null)
			{
				foreach (SynchronizationCookie synchronizationCookie in value)
				{
					syncCookieMap[synchronizationCookie.Name] = synchronizationCookie;
				}
			}
		}
	}

	public SynchronizationCookieContainer()
	{
		syncCookieMap = new Dictionary<string, SynchronizationCookie>();
	}

	internal void SetCookiesFromFilters(IFilterCollection filters)
	{
		if (filters == null)
		{
			throw new ArgumentNullException("filters");
		}
		foreach (IFilter filter in filters)
		{
			if (filter is IInputOutputFilter inputOutputFilter)
			{
				INamedPropertyDictionary properties = inputOutputFilter.FilterDescriptor.GetProperties();
				properties.TryGetValue("SynchronizationCookie", out var value);
				if (value != null)
				{
					string text = value.ToString();
					syncCookieMap[text] = new SynchronizationCookie(text, inputOutputFilter.Value);
				}
			}
		}
	}

	internal void SetFiltersFromCookie(IFilterCollection filters)
	{
		if (filters == null)
		{
			throw new ArgumentNullException("filters");
		}
		foreach (IFilter filter in filters)
		{
			if (filter is IInputOutputFilter inputOutputFilter)
			{
				INamedPropertyDictionary properties = inputOutputFilter.FilterDescriptor.GetProperties();
				properties.TryGetValue("SynchronizationCookie", out var value);
				if (value != null && syncCookieMap.ContainsKey(value.ToString()))
				{
					inputOutputFilter[0] = syncCookieMap[value.ToString()].Value;
				}
			}
		}
	}
}
