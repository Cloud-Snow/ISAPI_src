using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class AbstractContextExpressionImplWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>
{
	public ExpressionTypes Type { get; private set; }

	public Context Context { get; private set; }

	public AggregateContextExpression Parent { get; private set; }

	protected AbstractContextExpressionImplWCF(Context context, ServiceLocator<KeywordService> serviceLocator, long id, DateTime lastChanged, ExpressionTypes type, AggregateContextExpression parent)
		: base(serviceLocator, id, lastChanged)
	{
		Context = context;
		Type = type;
		Parent = parent;
	}
}
