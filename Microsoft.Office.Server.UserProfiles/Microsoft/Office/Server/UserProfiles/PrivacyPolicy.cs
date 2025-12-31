namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the privacy policy for whatever a user is applying to. </summary>
public enum PrivacyPolicy
{
	/// <summary>Makes it a requirement that the user fill in a value.</summary>
	Mandatory = 1,
	/// <summary>Opt-in to provide a privacy policy value for a property.</summary>
	OptIn = 2,
	/// <summary>Opt-out from providing a privacy policy value for a property.</summary>
	OptOut = 4,
	/// <summary>Turns off the feature and hides all related user interface.</summary>
	Disabled = 8
}
