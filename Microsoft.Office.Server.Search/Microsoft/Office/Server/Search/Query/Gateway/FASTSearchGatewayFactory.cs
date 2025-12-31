using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query.Gateway;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class FASTSearchGatewayFactory
{
	private static string currentSearchLocation;

	private static object gatewayInstanceLock;

	private static IDictionary<string, Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway> gatewayDictionary;

	private static object GatewayInstanceLock
	{
		get
		{
			if (gatewayInstanceLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref gatewayInstanceLock, value, null);
			}
			return gatewayInstanceLock;
		}
	}

	private static IDictionary<string, Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway> SearchGatewayDictionary
	{
		get
		{
			if (gatewayDictionary == null)
			{
				gatewayDictionary = new Dictionary<string, Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway>();
			}
			return gatewayDictionary;
		}
	}

	private FASTSearchGatewayFactory()
	{
		ULS.SendTraceTag(1731422000u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "FASTSearchGatewayFactory::FASTSearchGatewayFactory()");
	}

	internal static Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway GetGatewayInstance(SearchServiceApplication searchApp)
	{
		lock (GatewayInstanceLock)
		{
			if (searchApp == null)
			{
				throw new ArgumentNullException("searchApp");
			}
			string text = "FASTSearchGatewayFactory::GetGatewayInstance(" + searchApp.Name + ")";
			DateTime now = DateTime.Now;
			Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway value = null;
			string key = CreateKeyFromSearchAppId(searchApp);
			SearchGatewayDictionary.TryGetValue(key, out value);
			if (SearchGatewayChanged(ref value, searchApp))
			{
				if (SearchGatewayDictionary.ContainsKey(key))
				{
					SearchGatewayDictionary.Remove(key);
				}
				SearchGatewayDictionary.Add(key, value);
			}
			TimeSpan timeSpan = DateTime.Now.Subtract(now);
			ULS.SendTraceTag(1731424056u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}--Elapsed time creating gateway instance: {1}", text, timeSpan.TotalMilliseconds);
			return value;
		}
	}

	private static string CreateKeyFromSearchAppId(SearchServiceApplication searchApp)
	{
		return searchApp.Id.ToString();
	}

	private static bool SearchGatewayChanged(ref Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway searchGateway, SearchServiceApplication ssa)
	{
		if (SearchServerConfigLocationChanged(out var searchLocation, ssa) || searchGateway == null)
		{
			if (searchGateway != null)
			{
				try
				{
					searchGateway.Dispose();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1731424057u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "FASTSearchGatewayFactory::SearchGatewayChanged--Disposing old FASTSearchGateway failed. Ex: {0}", ex);
				}
			}
			try
			{
				searchGateway = new Microsoft.Office.Server.Search.Query.Gateway.FastSearchGateway(GetSearchConfiguration(searchLocation), GetSearchMapping(ssa));
				currentSearchLocation = searchLocation;
				return true;
			}
			catch (ArgumentException ex2)
			{
				ULS.SendTraceTag(1731424097u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "FASTSearchGatewayFactory::SearchGatewayChanged--FAST Search Configuation error. Ex: {0}", ex2);
				throw;
			}
		}
		return false;
	}

	protected static bool SearchServerConfigLocationChanged(out string searchLocation, SearchServiceApplication ssa)
	{
		searchLocation = currentSearchLocation;
		string text = ssa.FASTUserContextManagement.GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchQueryServiceLocation) as string;
		if (text != null && text.Equals(currentSearchLocation))
		{
			return false;
		}
		ULS.SendTraceTag(1731424098u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "FASTSearchGatewayFactory::SearchServerConfigLocationChanged--Either new instance of a Search Service Application({0}) has been created or config changed. Service location is '{1}'", ssa.Name, text);
		searchLocation = text;
		return true;
	}

	private static Hashtable GetSearchMapping(SearchServiceApplication ssa)
	{
		return ssa.FASTUserContextManagement.GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchManagedPropertyResultMapping) as Hashtable;
	}

	private static NameValueCollection GetSearchConfiguration(string searchLocation)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		nameValueCollection.Add("Com.FastSearch.Esp.Search.Wcf.Hosts", searchLocation);
		return nameValueCollection;
	}
}
