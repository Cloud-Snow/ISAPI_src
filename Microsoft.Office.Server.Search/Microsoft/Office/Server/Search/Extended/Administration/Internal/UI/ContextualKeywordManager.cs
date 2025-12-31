using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Search.Extended.Administration.Common;
using Microsoft.Office.Server.Search.Extended.Administration.Facade;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Extended.Administration.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ContextualKeywordManager
{
	private List<ContextualKeyword> listKeywords = new List<ContextualKeyword>();

	private string userContext = string.Empty;

	public List<ContextualKeyword> GetContextualKeywordList => listKeywords;

	public ContextualKeywordManager(KeywordCollection keywordCollection, string FilterColumn, string FilterText, string userContexts)
	{
		userContext = userContexts;
		FilterText = FilterText.ToUpperInvariant();
		if (keywordCollection == null)
		{
			return;
		}
		foreach (Keyword item in keywordCollection)
		{
			if (!string.IsNullOrEmpty(FilterText))
			{
				if (string.Equals(FilterText, "1", StringComparison.OrdinalIgnoreCase))
				{
					if (item.Term.ToUpperInvariant().Contains(FilterText))
					{
						AddKeywordToCollection(item);
					}
				}
				else
				{
					if (!(FilterColumn == "2"))
					{
						continue;
					}
					foreach (Synonym bestBet in item.BestBets)
					{
						if (bestBet.Name.ToUpperInvariant().Contains(FilterText))
						{
							AddKeywordToCollection(item);
						}
					}
				}
			}
			else
			{
				AddKeywordToCollection(item);
			}
		}
	}

	private void AddKeywordToCollection(Keyword keyword)
	{
		string term = keyword.Term;
		string text = "";
		SynonymCollection synonyms = keyword.Synonyms;
		foreach (Synonym item2 in synonyms)
		{
			text = ((!string.IsNullOrEmpty(text)) ? (text + ";" + item2.Name) : (text + item2.Name));
		}
		string synonyms2 = text;
		int count = keyword.FeaturedContent.Count;
		int promotionCount = keyword.Promotions.PromotionCount;
		int demotionCount = keyword.Promotions.DemotionCount;
		int count2 = keyword.BestBets.Count;
		DateTime lastChanged = keyword.LastChanged;
		ContextualKeyword item = new ContextualKeyword((term.Length > 50) ? (term.Substring(0, 50) + "....") : term, synonyms2, count, count2, promotionCount, demotionCount, lastChanged, SPHttpUtility.UrlKeyValueEncode(term), SPHttpUtility.UrlKeyValueEncode(userContext), SPHttpUtility.EcmaScriptStringLiteralEncode(term));
		listKeywords.Add(item);
	}

	public List<ContextualKeyword> GetSortedList(string SortExpression)
	{
		if (SortExpression.Length <= 1)
		{
			return listKeywords;
		}
		List<Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort> list = new List<Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort>();
		Regex regex = new Regex(";");
		string[] array = regex.Split(SortExpression);
		string[] array2 = array;
		foreach (string text in array2)
		{
			string sortcolumn = text.Trim().Split(' ')[0].Trim();
			string strA = text.Trim().Split(' ')[1].Trim();
			if (string.Compare(strA, "asc", StringComparison.OrdinalIgnoreCase) == 0)
			{
				list.Add(new Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort(sortcolumn, Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Ascending));
			}
			else
			{
				list.Add(new Microsoft.Office.Server.Search.Extended.Administration.Facade.ExtendedSearchSort(sortcolumn, Microsoft.Office.Server.Search.Extended.Administration.Common.SortDirection.Descending));
			}
		}
		Microsoft.Office.Server.Search.Extended.Administration.Internal.UI.KeywordComparer comparer = new Microsoft.Office.Server.Search.Extended.Administration.Internal.UI.KeywordComparer(list);
		listKeywords.Sort(comparer);
		return listKeywords;
	}
}
