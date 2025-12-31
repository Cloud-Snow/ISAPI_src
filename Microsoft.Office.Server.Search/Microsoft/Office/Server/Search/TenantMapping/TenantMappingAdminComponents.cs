using System;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.TenantMapping.Crawl;
using Microsoft.Ceres.SearchCore.TenantMapping.Move;
using Microsoft.Ceres.SearchCore.Utils.Topology;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TenantMapping.TenantMove;

namespace Microsoft.Office.Server.Search.TenantMapping;

internal class TenantMappingAdminComponents : IAdminComponents, IDisposable
{
	private readonly Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor accessor;

	private readonly Microsoft.Office.Server.Search.TenantMapping.TenantMove.ContentApiDocumentFeeder documentFeeder;

	private readonly AbstractSystemClient systemClient;

	public ITenantDatabaseRepository TenantDatabaseRepository { get; private set; }

	public IIndexSystemRepository IndexSystems { get; private set; }

	public ITopologyConfiguration Configuration { get; private set; }

	public ITenantIndexDeleter TenantIndexDeleter { get; private set; }

	public IIndexDiagnostics IndexController => systemClient.GetManagementAgentClient<IIndexDiagnostics>(systemClient.NodeName, "IndexController");

	public TenantMappingAdminComponents(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor accessor, ITenantDatabaseRepository tenants, ITopologyConfiguration config, IIndexSystemRepository indexSystems)
	{
		this.accessor = accessor;
		documentFeeder = new Microsoft.Office.Server.Search.TenantMapping.TenantMove.ContentApiDocumentFeeder(accessor);
		TenantIndexDeleter = new Microsoft.Office.Server.Search.TenantMapping.TenantMove.ContentApiTenantIndexDeleter(documentFeeder);
		systemClient = accessor.GetSystemClient();
		TenantDatabaseRepository = tenants;
		IndexSystems = indexSystems;
		Configuration = config;
	}

	public bool IsPaused()
	{
		return accessor.IsPaused() > 0;
	}

	public ITenantCrawler GetTenantCrawler(IndexSystemIndexType type)
	{
		return new Microsoft.Office.Server.Search.TenantMapping.TenantMove.SharepointTenantCrawler(new SystemClock(), accessor.CrawlStatisticsByContentSource, new Microsoft.Office.Server.Search.TenantMapping.TenantMove.SharepointTenantStatisticsGenerator(), Configuration);
	}

	public void Dispose()
	{
		documentFeeder.Dispose();
		systemClient.Disconnect();
	}
}
