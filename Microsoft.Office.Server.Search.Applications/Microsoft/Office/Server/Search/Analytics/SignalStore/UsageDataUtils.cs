using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal static class UsageDataUtils
{
	internal static readonly HashSet<string> DocExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".pdf" };

	internal static readonly HashSet<string> DocExtensionsExtended = new HashSet<string>(DocExtensions, StringComparer.OrdinalIgnoreCase)
	{
		".one", ".onepkg", ".vsdx", ".vsdm", ".vsd", ".vdx", ".vdw", ".vss", ".vssm", ".vssx",
		".vst", ".vstm", ".vstx", ".vtx", ".vsx", ".vsw", ".odc", ".ods", ".odt", ".odp"
	};

	internal static IEnumerable<IList<T>> GetBatches<T>(IEnumerable<T> a, int batchSize)
	{
		List<T> batch = new List<T>();
		IEnumerator enumerator = a.GetEnumerator();
		int numberOfItemsInBatch = 0;
		while (enumerator.MoveNext())
		{
			batch.Add((T)enumerator.Current);
			numberOfItemsInBatch++;
			if (numberOfItemsInBatch == batchSize)
			{
				yield return batch;
				numberOfItemsInBatch = 0;
				batch = new List<T>();
			}
		}
		if (numberOfItemsInBatch != 0)
		{
			yield return batch;
		}
	}

	internal static bool IsEligibleDocument(string serverRelativeUrl)
	{
		string extension;
		return IsEligibleDocument(serverRelativeUrl, out extension);
	}

	internal static bool IsEligibleDocument(string serverRelativeUrl, out string extension)
	{
		HashSet<string> eligibleExtensions = ((Microsoft.SharePoint.Flighting.Runtime.VariantConfiguration.IsGlobalExpFeatureToggleEnabled(Microsoft.SharePoint.Flighting.ExpFeatureId.ExtendedEligibleDocumentsSetSP) || VariantConfigurationCache.IsFeatureEnabled(Microsoft.Ceres.Flighting.ExpFeatureId.ExtendedEligibleDocumentsSet)) ? DocExtensionsExtended : DocExtensions);
		return IsEligibleDocument(eligibleExtensions, serverRelativeUrl, out extension);
	}

	internal static bool IsEligibleDocument(HashSet<string> eligibleExtensions, string serverRelativeUrl, out string extension)
	{
		int num = serverRelativeUrl.LastIndexOf('.');
		if (num > -1)
		{
			extension = serverRelativeUrl.Substring(num, serverRelativeUrl.Length - num);
			return eligibleExtensions.Contains(extension);
		}
		extension = string.Empty;
		return false;
	}

	internal static SearchServiceApplicationProxy GetSsaProxyForWebApplication(Guid webApplicationId)
	{
		SPWebApplication sPWebApplication = SPWebService.ContentService.WebApplications[webApplicationId];
		if (sPWebApplication != null)
		{
			SPServiceApplicationProxyGroup serviceApplicationProxyGroup = sPWebApplication.ServiceApplicationProxyGroup;
			if (serviceApplicationProxyGroup != null)
			{
				SearchServiceApplicationProxy searchServiceApplicationProxy = serviceApplicationProxyGroup.LookupDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
				if (searchServiceApplicationProxy != null)
				{
					return searchServiceApplicationProxy;
				}
				throw new ArgumentException("Failed to look up default proxy for webApplicationId " + webApplicationId);
			}
			throw new ArgumentException("SPWebApplication.ServiceApplicationProxyGroup is null for webApplicationId " + webApplicationId);
		}
		throw new ArgumentException("Could not retrieve SPWebAapplication for webApplicationId " + webApplicationId);
	}
}
