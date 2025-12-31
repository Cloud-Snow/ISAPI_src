using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ContextExpression : Describable, Identifiable
{
	ExpressionTypes Type { get; }

	AggregateContextExpression Parent { get; }

	Context Context { get; }

	[Obsolete("Do not use this method")]
	bool Evaluate(QueryContext qc);
}
