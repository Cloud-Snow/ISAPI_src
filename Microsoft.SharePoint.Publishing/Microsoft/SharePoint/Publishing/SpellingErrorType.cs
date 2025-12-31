namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents a type of spelling error, either a repeated word or a misspelled word.</summary>
public enum SpellingErrorType
{
	/// <summary>A word appears twice. </summary>
	RepeatWord,
	/// <summary>A word does not exist in the lexicon; most likely a misspelled word.</summary>
	UnknownWord
}
