using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface AggregateContextExpression : ContextExpression, Describable, Identifiable, ICollection<ContextExpression>, IEnumerable<ContextExpression>, IEnumerable
{
	[Obsolete("Use AddMatchExpression(IList<KeyValuePair<string, string>>)")]
	IList<KeyValueAtomicContextExpression> AddKeyValueExpression(IList<KeyValuePair<string, string>> pairs, ExpressionTypes type);

	[Obsolete("Use AddMatchExpression(string, string)")]
	KeyValueAtomicContextExpression AddKeyValueExpression(string key, string value, ExpressionTypes type);

	[Obsolete("Use AddAndExpression(), AddOrExpression() or AddNotExpression()")]
	AggregateContextExpression AddAggregateContextExpression(ExpressionTypes type);

	IList<KeyValueAtomicContextExpression> AddMatchExpression(IList<KeyValuePair<string, string>> pairs);

	KeyValueAtomicContextExpression AddMatchExpression(string key, string value);

	AggregateContextExpression AddAndExpression();

	AggregateContextExpression AddOrExpression();

	AggregateContextExpression AddNotExpression();
}
