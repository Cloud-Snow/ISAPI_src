namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the type of separator character used to separate multiple values for a property.</summary>
public enum MultiValueSeparator
{
	/// <summary>The separator character for multiple values is a comma.</summary>
	Comma = 0,
	/// <summary>The separator character for multiple values is a semicolon.</summary>
	Semicolon = 1,
	/// <summary>The separator character for multiple values is a new line character.</summary>
	Newline = 2,
	/// <summary>The separator character for multiple values is an unknown character.</summary>
	Unknown = 255
}
