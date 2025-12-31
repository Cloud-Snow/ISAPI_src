namespace Microsoft.SharePoint.Publishing;

/// <summary>Describes errors that can occur during spell checking.</summary>
public enum SpellCheckErrorCode
{
	/// <summary>Specifies the spelling checker did not return any errors.</summary>
	Ok,
	/// <summary>Specifies the current user's credentials could not be authenticated to use the spellchecker.</summary>
	UserNotAuthenticated,
	/// <summary>Specifies the spelling checker feature is not installed.</summary>
	SpellCheckerNotInstalled,
	/// <summary>Specifies the spellchecker returned an unexpected error.</summary>
	UnexpectedError
}
