using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Ceres.SearchCore.TenantMapping.Location;

namespace Microsoft.Office.Server.Search.TenantMapping.CTS;

public class TenantIndexSystemMappingFeedProducer : SingleOutputProducer<TenantIndexSystemMappingFeedOperator>
{
	private Microsoft.Office.Server.Search.TenantMapping.TenantIndexSystemMapper mapper;

	private readonly TenantIndexSystemMappingFeedOperator op;

	private readonly IRecordSetTypeDescriptor typeDescriptor;

	private readonly ITenantLocationLookup tenantLocationLookup;

	internal TenantIndexSystemMappingFeedProducer(TenantIndexSystemMappingFeedOperator op, IRecordSetTypeDescriptor typeDescriptor, ITenantLocationLookup tenantLocationLookup)
	{
		this.op = op;
		this.typeDescriptor = typeDescriptor;
		this.tenantLocationLookup = tenantLocationLookup;
	}

	protected override void Initialize()
	{
		base.Initialize();
		mapper = new Microsoft.Office.Server.Search.TenantMapping.TenantIndexSystemMapper(tenantLocationLookup, typeDescriptor, base.OutputType, op.TenantIdField, op.IndexSystemField, op.ScratchIndexSystemField, base.InputProperties.RecordSetType.RecordType.Count);
		base.OutputProperties = new RecordSetProperties(base.OutputType, mapper.PrimaryRecord);
	}

	public override void ProcessRecord(IRecord record)
	{
		SetNextRecord(mapper.ProcessRecord(record));
	}
}
