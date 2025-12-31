namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the scopes compilation state values for the <see cref="P:Microsoft.Office.Server.Search.Administration.Scopes.CompilationState" /> property of the <see cref="T:Microsoft.Office.Server.Search.Administration.Scopes" /> class</summary>
public enum ScopesCompilationState
{
	/// <summary>Indicates that scopes are not being compiled at this time. </summary>
	Idle,
	/// <summary>Indicates that the scopes system is currently compiling scopes.</summary>
	Compiling
}
