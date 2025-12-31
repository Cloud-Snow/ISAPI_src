namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the types of scope rules in Enterprise Search.</summary>
public enum ScopeRuleType
{
	/// <summary>Specifies that the scope rule includes all content.</summary>
	AllContent,
	/// <summary>Specifies that the scope rule is based on the display URL for the content items.</summary>
	Url,
	/// <summary>Specifies that the scope rule is based on a managed property value.</summary>
	PropertyQuery
}
