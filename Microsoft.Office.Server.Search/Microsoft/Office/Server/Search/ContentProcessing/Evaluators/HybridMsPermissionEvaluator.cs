using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

public class HybridMsPermissionEvaluator : ProducerEvaluator<HybridMsPermissionOperator>
{
	private INodeLocal nodeLocal;

	public HybridMsPermissionEvaluator(INodeLocal nodeLocal)
	{
		this.nodeLocal = nodeLocal;
	}

	protected override IRecordProducer GetProducer(HybridMsPermissionOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		return new Microsoft.Office.Server.Search.ContentProcessing.Evaluators.HybridMsPermissionProducer(nodeLocal);
	}
}
