using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Office.Server.Search.TermStore.Operators;
using Microsoft.Office.Server.Search.TermStore.Processing;

namespace Microsoft.Office.Server.Search.TermStore;

internal sealed class TermStoreEvaluatorBinder : AbstractEvaluatorBinder
{
	public override Evaluator BindEvaluator(OperatorBase op, IEvaluationContext context)
	{
		if (op is Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator)
		{
			return new Microsoft.Office.Server.Search.TermStore.Processing.TermStoreLookupEvaluator();
		}
		if (op is Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator)
		{
			return new Microsoft.Office.Server.Search.TermStore.Processing.TaxonomyDictionarySizeDBWriterEvaluator();
		}
		return null;
	}

	protected override void AddBoundOperators()
	{
		Add(typeof(Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator));
		Add(typeof(Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator));
	}
}
