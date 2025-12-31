using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class AggregateExpressionOrImplWCF : AggregateExpressionNodeImplWCF
{
	public AggregateExpressionOrImplWCF(Context context, ServiceLocator<KeywordService> serviceLocator, long id, AggregateContextExpression parent)
		: base(context, serviceLocator, id, ExpressionTypes.OR, parent)
	{
	}

	protected override bool doEvaluate(bool result, bool currentResult)
	{
		if (!result)
		{
			return currentResult;
		}
		return true;
	}
}
