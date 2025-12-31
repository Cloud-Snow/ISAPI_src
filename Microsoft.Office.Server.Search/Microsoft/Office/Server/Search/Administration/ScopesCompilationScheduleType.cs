namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the scope compilation schedule types.</summary>
public enum ScopesCompilationScheduleType
{
	/// <summary>Scope compilation only occurs when the <see cref="M:Microsoft.Office.Server.Search.Administration.Scopes" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.Scopes" /> class is called.</summary>
	None,
	/// <summary>Scope compilation occurs automatically on a self-adjusting schedule.</summary>
	Automatic,
	/// <summary>Scope compilation occurs based on the schedule specified by the administrator.</summary>
	Custom
}
