using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.Serialization;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;

namespace Microsoft.Office.Server.Search.Portability.Helpers;

internal sealed class SearchConfigurationExportHelper
{
	private readonly IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler> configurationHandlers;

	internal SearchConfigurationExportHelper(Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
		: this(Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.CreateDefaultConfigurationHandlers(searchConfigurationPortabilityContext))
	{
	}

	internal SearchConfigurationExportHelper(IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler> configurationHandlers)
	{
		this.configurationHandlers = configurationHandlers;
	}

	internal Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> ExportSearchSiteSubscriptionConfiguration(IEnumerable<SearchObjectOwner> configurationOwners)
	{
		ULS.SendTraceTag(8754705u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Export started");
		Stopwatch stopwatch = Stopwatch.StartNew();
		Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> result = configurationOwners.ToDictionary((SearchObjectOwner searchObjectOwner) => searchObjectOwner, ExportSearchConfigurationForOwningScope);
		stopwatch.Stop();
		ULS.SendTraceTag(8754706u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Export completed in {0} ms", stopwatch.ElapsedMilliseconds);
		return result;
	}

	private IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration> ExportSearchConfigurationForOwningScope(SearchObjectOwner searchObjectOwner)
	{
		List<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration> list = new List<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>();
		foreach (Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler configurationHandler in configurationHandlers)
		{
			Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration searchConfiguration = configurationHandler.Export(searchObjectOwner);
			ULS.SendTraceTag(8754707u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Settings Export for Owner: {0}, Configuration type: {1}, Completed", searchObjectOwner, configurationHandler.GetType());
			if (searchConfiguration != null)
			{
				list.Add(searchConfiguration);
			}
		}
		return list;
	}

	internal static void WriteSearchConfigurationSettings(XmlWriter xmlWriter, Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> searchConfiguration)
	{
		DataContractSerializer dataContractSerializer = Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.CreateXmlSerializer(Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityHelper.DefaultConfigurationTypes);
		dataContractSerializer.WriteObject(xmlWriter, searchConfiguration);
	}
}
