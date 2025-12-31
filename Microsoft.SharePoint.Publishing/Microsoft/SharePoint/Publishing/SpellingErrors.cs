namespace Microsoft.SharePoint.Publishing;

/// <summary>List of misspellings for a chunk of text.</summary>
public struct SpellingErrors
{
	/// <summary>Index of the text chunk where spelling errors appear.</summary>
	public int chunkIndex;

	/// <summary>List of spelling errors that were identified.</summary>
	public FlaggedWord[] flaggedWords;
}
