namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the scope rule filter types.</summary>
public enum ScopeRuleFilterBehavior
{
	/// <summary>All items matching this rule are included in the scope, unless they match another scope rule that excludes them.</summary>
	Include,
	/// <summary>Content items included in the scope must match this rule.</summary>
	Require,
	/// <summary>All items matching this rule are explicitly excluded from the scope.</summary>
	Exclude
}
