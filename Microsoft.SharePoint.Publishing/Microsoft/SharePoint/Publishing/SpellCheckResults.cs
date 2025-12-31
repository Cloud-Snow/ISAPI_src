namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents results returned by the Web service.</summary>
public struct SpellCheckResults
{
	/// <summary>Specifies an error code.</summary>
	public SpellCheckErrorCode errorCode;

	/// <summary>Specifies the language that is detected when using language auto-detection.</summary>
	public int detectedLanguage;

	/// <summary>Specifies an array of SpellingErrors for each chunk of text where spelling errors were detected.</summary>
	public SpellingErrors[] spellingErrors;

	/// <summary>Specifies an array that includes all the spelling suggestions. </summary>
	public SpellingSuggestions[] spellingSuggestions;
}
