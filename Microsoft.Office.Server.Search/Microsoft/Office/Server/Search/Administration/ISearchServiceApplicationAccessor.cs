using System;
using System.Collections.Generic;
using System.Data;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Office.Server.Search.Administration.Topology;

namespace Microsoft.Office.Server.Search.Administration;

internal interface ISearchServiceApplicationAccessor
{
	Microsoft.Office.Server.Search.Administration.SearchApi SearchApi { get; }

	Microsoft.Office.Server.Search.Administration.SearchApi SettingsSearchApi { get; }

	string ApplicationName { get; }

	bool QueryGraph { get; set; }

	ISearchTopology ActiveTopology { get; }

	List<Microsoft.Office.Server.Search.Administration.SearchSetting> SearchSettings { get; }

	Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager SearchTopologyManager { get; }

	DataTable CrawlStatisticsByContentSource { get; }

	List<int> PluggableSecurityTrimmerIds { get; set; }

	Guid SearchServiceApplicationId { get; }

	AbstractSystemClient GetSystemClient(IList<Uri> systemManagerLocations = null);

	int IsPaused();

	bool isNullSsa();
}
