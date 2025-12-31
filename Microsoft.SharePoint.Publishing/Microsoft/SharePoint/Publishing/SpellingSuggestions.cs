namespace Microsoft.SharePoint.Publishing;

/// <summary>Lists the spelling suggestions for a misspelled word.</summary>
public struct SpellingSuggestions
{
	/// <summary>Specifies a misspelled word that has been flagged.</summary>
	public string word;

	/// <summary>Specifies a list of spelling suggestions for a misspelled word.</summary>
	public string[] sug;
}
