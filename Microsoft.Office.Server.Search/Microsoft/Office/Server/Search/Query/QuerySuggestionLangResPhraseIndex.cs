using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Ceres.NlpBase.WordBreaker;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal class QuerySuggestionLangResPhraseIndex
{
	private Dictionary<PhraseKey, List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence>> _index;

	private void IndexPhraseByToken(string strToken, Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase phrase, int iOccurrence, int iLength)
	{
		PhraseKey key = new PhraseKey(phrase.TenantId, phrase.SiteId, phrase.WebId, phrase.SourceId, strToken);
		List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence> list = LookupIndex(key);
		if (list == null)
		{
			list = new List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence>();
			_index.Add(key, list);
		}
		list.Add(new Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence(phrase, iOccurrence, iLength));
	}

	public QuerySuggestionLangResPhraseIndex()
	{
		_index = new Dictionary<PhraseKey, List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence>>();
	}

	public List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence> LookupIndex(PhraseKey key)
	{
		List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence> value = null;
		_index.TryGetValue(key, out value);
		return value;
	}

	public void IndexPhrase(WordBreakerContext wbContext, StemmerContext stmContext, CultureInfo culture, Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase phrase)
	{
		Microsoft.Office.Server.Search.Query.PhraseToTokenTree phraseToTokenTree = new Microsoft.Office.Server.Search.Query.PhraseToTokenTree(wbContext, stmContext, UserPreference.GetWordBreakerLanguage(culture.LCID), phrase.Phrase, fStemming: false, StemmerType.Standard);
		int iMaxOccurrence = 0;
		phraseToTokenTree.ForEachNode(fIncludeInflections: true, delegate(Microsoft.Office.Server.Search.Query.TokenTreeNode token)
		{
			IndexPhraseByToken(token.Token, phrase, token.Position, token.Length);
			int num = token.Position + token.Length;
			if (iMaxOccurrence < num)
			{
				iMaxOccurrence = num;
			}
			return Microsoft.Office.Server.Search.Query.PhraseToTokenTree.TraversalContinuation.ContinueAll;
		});
		phrase.SetTermCount((iMaxOccurrence > 0) ? (iMaxOccurrence - 1) : 0);
	}

	public List<Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase> FindMatchingPhrases(Guid tenantId, Guid siteId, Guid webId, Guid sourceId, Microsoft.Office.Server.Search.Query.TokenDictionary query, KeywordInclusion inclusion)
	{
		Dictionary<string, Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase> dictionary = new Dictionary<string, Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase>();
		foreach (string tokenKey in query.TokenKeys)
		{
			PhraseKey key = new PhraseKey(tenantId, siteId, webId, sourceId, tokenKey);
			List<Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence> list = LookupIndex(key);
			if (list == null)
			{
				continue;
			}
			foreach (Microsoft.Office.Server.Search.Query.QuerySuggestionPhraseOccurrence item in list)
			{
				Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase value = null;
				if (!dictionary.TryGetValue(item.Phrase.Phrase, out value))
				{
					value = item.Phrase.Clone();
					value.ResetMatchedTerms();
					dictionary.Add(value.Phrase, value);
				}
				value.SetMatchedTerm(item.Occurrence, item.Length);
			}
		}
		List<Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase> list2 = null;
		foreach (Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase value2 in dictionary.Values)
		{
			if (inclusion == KeywordInclusion.AllKeywords)
			{
				if (value2.AllTermsMatched)
				{
					if (list2 == null)
					{
						list2 = new List<Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase>();
					}
					list2.Add(value2);
				}
			}
			else
			{
				if (list2 == null)
				{
					list2 = new List<Microsoft.Office.Server.Search.Query.QuerySuggestionLangResPhrase>();
				}
				list2.Add(value2);
			}
		}
		return list2;
	}
}
