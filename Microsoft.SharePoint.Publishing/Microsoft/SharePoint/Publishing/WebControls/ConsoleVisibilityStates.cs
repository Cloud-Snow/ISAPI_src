namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>This bitmask represents the conditions under which the contents of a ConsoleVisibilityContainer object are displayed.</summary>
public enum ConsoleVisibilityStates
{
	/// <summary>Never show anything in the container.</summary>
	Never = 0,
	/// <summary>Show what is in the container only if there is an error.</summary>
	Error = 1,
	/// <summary>Show what is in the container only if the user has selected a preference to do so.</summary>
	UserPreference = 2,
	/// <summary>Show what is in the container only if the current view of the page is non-published.</summary>
	NonPublished = 4,
	/// <summary>Always show what is in the container.</summary>
	Always = int.MaxValue
}
