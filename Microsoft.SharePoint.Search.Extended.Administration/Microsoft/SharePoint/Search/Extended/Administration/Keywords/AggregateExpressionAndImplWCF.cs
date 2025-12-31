using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class AggregateExpressionAndImplWCF : AggregateExpressionNodeImplWCF
{
	public AggregateExpressionAndImplWCF(Context context, ServiceLocator<KeywordService> serviceLocator, long id, AggregateContextExpression parent)
		: base(context, serviceLocator, id, ExpressionTypes.AND, parent)
	{
	}

	protected override bool doEvaluate(bool result, bool currentResult)
	{
		if (result)
		{
			return currentResult;
		}
		return false;
	}
}
