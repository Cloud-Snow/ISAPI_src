using System;
using System.Globalization;
using Microsoft.Ceres.ContentEngine.Util.Exceptions;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.ContentProcessing.Util;

internal static class SsaUtil
{
	private static Guid _id = Guid.Empty;

	internal static SearchServiceApplication GetSearchServiceApplication(INodeLocal nodeLocal)
	{
		if (_id != Guid.Empty)
		{
			return SearchServiceApplication.GetApplication(_id);
		}
		SearchServiceApplication searchServiceApplication = null;
		string text;
		try
		{
			text = (string)nodeLocal.NodeProperties["Managed.Node.SearchServiceApplicationName"];
		}
		catch (Exception innerException)
		{
			throw CtsProcessingErrors.CreateError(700005, innerException);
		}
		SearchService service = SearchService.Service;
		if (service != null)
		{
			foreach (SPServiceApplication searchApplication in service.SearchApplications)
			{
				searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication != null)
				{
					if (string.Equals(searchServiceApplication.ApplicationName, text))
					{
						break;
					}
					searchServiceApplication = null;
				}
			}
		}
		if (searchServiceApplication == null || string.IsNullOrEmpty(text))
		{
			throw CtsProcessingErrors.CreateError(700004);
		}
		_id = searchServiceApplication.Id;
		return SearchServiceApplication.GetApplication(_id);
	}

	internal static bool GetBoolProperty(INodeLocal localNode, string key, bool fallback)
	{
		return GetBoolProperty(GetSearchServiceApplication(localNode), key, fallback);
	}

	internal static bool GetBoolProperty(SearchServiceApplication ssa, string key, bool fallback)
	{
		try
		{
			object property = ssa.GetProperty(key);
			return Convert.ToBoolean(property, CultureInfo.InvariantCulture);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(7902992u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search content service configuration property {0} (bool) not set, using fallback value {1}", key, fallback);
			return fallback;
		}
	}

	internal static int GetIntProperty(INodeLocal localNode, string key, int fallback)
	{
		return GetIntProperty(GetSearchServiceApplication(localNode), key, fallback);
	}

	internal static int GetIntProperty(SearchServiceApplication ssa, string key, int fallback)
	{
		try
		{
			object property = ssa.GetProperty(key);
			return Convert.ToInt32(property, CultureInfo.InvariantCulture);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(6853403u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search content service configuration property {0} (int) not set, using fallback value {1}", key, fallback);
			return fallback;
		}
	}

	internal static string GetStringProperty(INodeLocal localNode, string key, string fallback)
	{
		return GetStringProperty(GetSearchServiceApplication(localNode), key, fallback);
	}

	internal static string GetStringProperty(SearchServiceApplication ssa, string key, string fallback)
	{
		try
		{
			return (string)ssa.GetProperty(key);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(6853404u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search content service configuration property {0} (string) not set, using fallback value {1}", key, fallback ?? "");
			return fallback;
		}
	}
}
