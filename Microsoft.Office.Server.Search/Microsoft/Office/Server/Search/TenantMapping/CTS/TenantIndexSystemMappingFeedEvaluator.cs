using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.TenantMapping.Location;
using Microsoft.Ceres.SearchCore.Utils.Topology;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.Office.Server.Search.ContentProcessing.Evaluators;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.TenantMapping.CTS;

internal sealed class TenantIndexSystemMappingFeedEvaluator : ProducerEvaluator<TenantIndexSystemMappingFeedOperator>
{
	private readonly ITenantLocationLookup locationLookup;

	internal TenantIndexSystemMappingFeedEvaluator()
		: this(null)
	{
	}

	internal TenantIndexSystemMappingFeedEvaluator(ITenantLocationLookup locationLookup)
	{
		this.locationLookup = locationLookup;
	}

	private ITenantLocationLookup CreateLookup(IndexSystemIndexType type)
	{
		Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(CtsSharepointEvaluatorBinder.LocalNode));
		IIndexSystemRepository indexSystems = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetIndexSystems(ssa);
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
		ITopologyConfiguration settings = Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.GetSettings(ssa);
		return TenantLookupFactory.CreateForFeed(indexSystems, type, tenantRepository, settings);
	}

	protected override IRecordProducer GetProducer(TenantIndexSystemMappingFeedOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		ITenantLocationLookup tenantLocationLookup = locationLookup ?? CreateLookup(op.IndexSystemType);
		return new TenantIndexSystemMappingFeedProducer(op, type, tenantLocationLookup);
	}
}
