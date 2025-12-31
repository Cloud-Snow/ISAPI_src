using System;
using Microsoft.Ceres.ContentEngine.Processing.Security;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types.BuiltIn;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Office.Server.Search.ContentProcessing.AclMapper;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

internal class HybridMsPermissionProducer : AbstractMsPermissionProducer<HybridMsPermissionOperator>
{
	private readonly Microsoft.Office.Server.Search.ContentProcessing.AclMapper.AclMapper mapper;

	private int isExternalContentPosition;

	protected override void Initialize()
	{
		base.Initialize();
		isExternalContentPosition = base.InputProperties.RecordSetType.RecordType.Position(base.Operator.IsExternalContentFieldName);
		ULS.SendTraceTag(7476501u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, (isExternalContentPosition >= 0) ? "{0}: ACL Mapping will be enabled per document, based on the \"{1}\" field" : "{0}: ACL Mapping will be disabled for all documents, as input record schema lacks the field \"{1}\"", ((OperatorBase)(object)base.Operator).FullLabel, base.Operator.IsExternalContentFieldName);
	}

	protected bool? IsExternalContent(IRecord record)
	{
		return ((isExternalContentPosition >= 0 && record != null) ? (record[isExternalContentPosition] as IBooleanField) : null)?.NullableBooleanValue;
	}

	internal HybridMsPermissionProducer(INodeLocal nodeLocal)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(6853401u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, "HybridMsPermissionProducer: Creating an instance.");
		}
		mapper = Microsoft.Office.Server.Search.ContentProcessing.AclMapper.AclMapper.Create(nodeLocal);
	}

	protected override ClaimsCollection MapAcls(ClaimsCollection claims, Guid tenantId, IRecord record)
	{
		bool? flag = IsExternalContent(record);
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(6853402u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, "{0}, HybridMsPermissionProducer.MapAcls called. IsExternalContent: {1}", ((OperatorBase)(object)base.Operator).FullLabel, flag);
		}
		if (!flag.HasValue || !flag.Value)
		{
			return claims;
		}
		return mapper.Map(tenantId, claims);
	}
}
