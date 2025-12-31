namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the scope compilation types. </summary>
public enum ScopeCompilationType
{
	/// <summary>The scope is compiled only if there are greater than 24 scope rules.</summary>
	ConditionalCompile,
	/// <summary>The scope is always compiled.</summary>
	AlwaysCompile
}
