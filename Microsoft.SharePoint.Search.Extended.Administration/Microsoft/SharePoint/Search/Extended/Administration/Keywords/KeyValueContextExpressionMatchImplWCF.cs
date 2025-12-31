using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class KeyValueContextExpressionMatchImplWCF : AbstractKeyValueContextExpressionImplWCF
{
	public KeyValueContextExpressionMatchImplWCF(Context c, ServiceLocator<KeywordService> serviceLocator, long id, string key, string value, AggregateContextExpression parent)
		: base(c, serviceLocator, id, key, value, ExpressionTypes.MATCH, parent)
	{
	}

	protected override bool doEvaluate(QueryContext qc, string key, string value)
	{
		return qc.ContainsValue(key, value);
	}
}
