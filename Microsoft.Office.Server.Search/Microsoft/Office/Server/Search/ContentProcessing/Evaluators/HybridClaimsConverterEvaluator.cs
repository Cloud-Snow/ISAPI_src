using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

public class HybridClaimsConverterEvaluator : ProducerEvaluator<HybridClaimsConverterOperator>
{
	private readonly INodeLocal nodeLocal;

	public HybridClaimsConverterEvaluator(INodeLocal nodeLocal)
	{
		this.nodeLocal = nodeLocal;
	}

	protected override IRecordProducer GetProducer(HybridClaimsConverterOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		return new Microsoft.Office.Server.Search.ContentProcessing.Evaluators.HybridClaimsConverterProducer(nodeLocal);
	}
}
