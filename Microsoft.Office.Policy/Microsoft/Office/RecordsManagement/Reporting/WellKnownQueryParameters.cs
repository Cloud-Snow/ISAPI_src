namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Contains the common query parameters of a report.</summary>
public static class WellKnownQueryParameters
{
	/// <summary>Constraint to limit events for a list in the specified Web.</summary>
	public const string List = "List";

	/// <summary>Constraint to limit events for the specified list in the Web.</summary>
	public const string Web = "web";

	public const string Item = "ID";

	public const string Type = "Type";

	public const string TimeFrame = "TimeFrame";

	public const string Scope = "Scope";

	public const string Tenant = "Tenant";

	public const string ServiceApplication = "AppId";

	public const string OverrideItemUrl = "ItemUrl";

	internal const string SiteCompatibilityLevel = "SiteCompatLevel";
}
