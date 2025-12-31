using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Operators.PlugIns;
using Microsoft.Office.Server.Search.TermStore.Operators;

namespace Microsoft.Office.Server.Search.TermStore;

[DynamicComponent]
public class TermStoreOperatorSource : NamedPlugInSource<OperatorBase>
{
	protected override void AddPlugIns()
	{
		Add(typeof(Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator), () => new Microsoft.Office.Server.Search.TermStore.Operators.TermStoreLookupOperator());
		Add(typeof(Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator), () => new Microsoft.Office.Server.Search.TermStore.Operators.TaxonomyDictionarySizeDBWriterOperator());
	}
}
