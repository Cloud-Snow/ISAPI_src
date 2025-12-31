namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the type of the audience. </summary>
public enum AudienceType
{
	/// <summary>Global rules-based audience.</summary>
	Global = 1,
	/// <summary>A distribution list.</summary>
	DL = 2,
	/// <summary>A SharePoint group.</summary>
	SharePointGroup = 4
}
