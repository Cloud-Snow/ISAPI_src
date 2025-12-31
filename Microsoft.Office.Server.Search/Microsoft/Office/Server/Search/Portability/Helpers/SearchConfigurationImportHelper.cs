using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.Serialization;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Portability.Helpers;

internal sealed class SearchConfigurationImportHelper
{
	private readonly Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext;

	internal SearchConfigurationImportHelper(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		this.searchConfigurationPortabilityContext = searchConfigurationPortabilityContext;
	}

	public void ImportSearchSiteSubscriptingConfiguration(IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> searchConfigurationMap)
	{
		if (searchConfigurationPortabilityContext.IsRemote)
		{
			SPSiteSubscription siteSubscriptionObject = Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.GetSiteSubscriptionObject(searchConfigurationMap);
			HashSet<SearchObjectOwner> allSearchObjectOwners = Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.GetAllSearchObjectOwners(siteSubscriptionObject);
			searchConfigurationMap = ReplaceOwnersInSearchConfiguration(searchConfigurationMap, allSearchObjectOwners);
		}
		DoImportSearchSiteSubscriptionConfiguration(searchConfigurationMap);
	}

	private static IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> ReplaceOwnersInSearchConfiguration(IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> searchConfiguration, HashSet<SearchObjectOwner> allSeachObjectOwners)
	{
		Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> dictionary = new Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>();
		foreach (KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> ownerConfigurationPair in searchConfiguration)
		{
			Func<SearchObjectOwner, bool> predicate = delegate(SearchObjectOwner owner)
			{
				KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> keyValuePair2 = ownerConfigurationPair;
				return owner.Equals(keyValuePair2.Key);
			};
			SearchObjectOwner key = allSeachObjectOwners.First(predicate);
			KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> keyValuePair = ownerConfigurationPair;
			dictionary.Add(key, keyValuePair.Value);
		}
		return dictionary;
	}

	private void DoImportSearchSiteSubscriptionConfiguration(IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> adjustedSearchConfiguration)
	{
		ULS.SendTraceTag(8754708u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Import started");
		Stopwatch stopwatch = Stopwatch.StartNew();
		foreach (KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> item in adjustedSearchConfiguration)
		{
			foreach (Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration item2 in item.Value)
			{
				ULS.SendTraceTag(8754709u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Import for Owner: {0}, Configuration type: {1}, Started", item.Key, item2.GetType());
				item2.Import(searchConfigurationPortabilityContext, item.Key);
			}
		}
		stopwatch.Stop();
		ULS.SendTraceTag(8754710u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Import completed in {0} ms", stopwatch.ElapsedMilliseconds);
	}

	internal static IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> ReadSearchConfigurationSettings(XmlReader xmlReader)
	{
		DataContractSerializer dataContractSerializer = Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.CreateXmlSerializer(Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.DefaultConfigurationTypes);
		return (Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>)dataContractSerializer.ReadObject(xmlReader);
	}
}
