using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Context : IComparable<Context>, Describable, Identifiable
{
	ICollection<SearchSetting> SearchSettings { get; }

	SearchSettingGroup Group { get; }

	AggregateContextExpression ContextExpression { get; }

	[Obsolete("Should not be used by admin client developers.")]
	bool Evaluate(QueryContext qc);

	[Obsolete("Use AddAndExpression(), AddOrExpression() or AddNotExpression()")]
	AggregateContextExpression AddAggregateContextExpression(ExpressionTypes type);

	AggregateContextExpression AddAndExpression();

	AggregateContextExpression AddOrExpression();

	AggregateContextExpression AddNotExpression();
}
