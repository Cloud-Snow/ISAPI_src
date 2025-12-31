namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the scope compilation state values.</summary>
public enum ScopeCompilationState
{
	/// <summary>The scope is empty.</summary>
	Empty,
	/// <summary>The scope compilation is invalid.</summary>
	Invalid,
	/// <summary>The scope query needs to be expanded.</summary>
	QueryExpanded,
	/// <summary>The scope needs to be compiled.</summary>
	NeedsCompile,
	/// <summary>The scope is compiled.</summary>
	Compiled,
	/// <summary>The scope needs to be recompiled.</summary>
	NeedsRecompile
}
