namespace Microsoft.Office.Server.Search.Query;

internal class QuerySuggestionPhraseOccurrence
{
	private Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase _phrase;

	private int _iOccurrence;

	private int _iLength;

	public Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase Phrase => _phrase;

	public int Occurrence => _iOccurrence;

	public int Length => _iLength;

	public QuerySuggestionPhraseOccurrence(Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase phrase, int iOccurrence, int iLength)
	{
		_phrase = phrase;
		_iOccurrence = iOccurrence;
		_iLength = iLength;
	}
}
