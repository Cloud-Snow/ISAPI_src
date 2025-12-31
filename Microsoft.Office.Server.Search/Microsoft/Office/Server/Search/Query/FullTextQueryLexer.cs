using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Microsoft.Office.Server.Search.Query;

internal sealed class FullTextQueryLexer
{
	private static readonly string s_strParseReg = "(?<operator>\\b((AND)|(OR)|(NOT)|(NEAR))\\b)|(?<punct>\\(|\\))|(?<aggregate>(?<op>((ALL)|(ANY)|(NONE)))\\s*\\((?<tlist>[^\\)]*)\\))|(?<words>(WORDS))|(?<phrase>((?<excluded>-)|(?<included>\\+))?(\"(?<qvalue>((\"\")|[^\"])+)\"\\s*(,)?))|(?<prefix>((?<excluded>-)|(?<included>\\+))?(?<pvalue>[^\\s\"\\(\\),]+)\\*)|(?<term>((?<excluded>-)|(?<included>\\+))?(?<value>([^\\s\"\\(\\),]+)))";

	private static readonly Regex s_parseReg = new Regex(s_strParseReg, RegexOptions.ExplicitCapture | RegexOptions.Compiled);

	private string m_keywords;

	private int m_keywordsMaxNestedParenthesis;

	private List<Microsoft.Office.Server.Search.Query.FullTextParseToken> m_tokens;

	private int m_currentTokenIndex;

	internal int TokenCount => m_tokens.Count;

	internal Microsoft.Office.Server.Search.Query.FullTextParseToken CurrentToken
	{
		get
		{
			if (m_currentTokenIndex >= TokenCount)
			{
				return null;
			}
			return m_tokens[m_currentTokenIndex];
		}
	}

	internal FullTextQueryLexer(string keywords, int keywordsMaxNestedParenthesis)
	{
		m_keywords = keywords;
		m_keywordsMaxNestedParenthesis = keywordsMaxNestedParenthesis;
		MatchCollection matches = s_parseReg.Matches(keywords);
		m_tokens = LoadTokens(matches);
		ResetCurrentToken();
	}

	private void CheckBracketParity(List<Microsoft.Office.Server.Search.Query.FullTextParseToken> tokens)
	{
		int num = 0;
		for (int i = 0; i < tokens.Count; i++)
		{
			Microsoft.Office.Server.Search.Query.FullTextParseToken fullTextParseToken = tokens[i];
			switch (fullTextParseToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.LBracket:
				num++;
				if (num > m_keywordsMaxNestedParenthesis)
				{
					throw new InvalidOperationException("Too many nested Parenthesis");
				}
				break;
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket:
				num--;
				if (num < 0)
				{
					throw new InvalidOperationException("Non-balansed Parenthesis");
				}
				break;
			}
		}
	}

	private void CheckInclusionsExclusions(List<Microsoft.Office.Server.Search.Query.FullTextParseToken> tokens)
	{
		for (int i = 0; i < tokens.Count; i++)
		{
			if (tokens[i].Included)
			{
				switch (tokens[i].TokenType)
				{
				case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word:
				case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix:
					if (!char.IsLetter(tokens[i].RawString[0]))
					{
						tokens[i].RawString = "+" + tokens[i].RawString;
						tokens[i].Included = false;
						tokens[i].TokenType = Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word;
					}
					break;
				}
			}
			else
			{
				if (!tokens[i].Excluded)
				{
					continue;
				}
				switch (tokens[i].TokenType)
				{
				case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word:
				case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix:
					if (!char.IsLetter(tokens[i].RawString[0]))
					{
						tokens[i].RawString = "-" + tokens[i].RawString;
						tokens[i].Excluded = false;
						tokens[i].TokenType = Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word;
					}
					else
					{
						Microsoft.Office.Server.Search.Query.FullTextParseToken item2 = new Microsoft.Office.Server.Search.Query.FullTextParseToken("-", Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NOT);
						tokens.Insert(i, item2);
						i++;
					}
					break;
				case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase:
				{
					Microsoft.Office.Server.Search.Query.FullTextParseToken item = new Microsoft.Office.Server.Search.Query.FullTextParseToken("-", Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NOT);
					tokens.Insert(i, item);
					i++;
					break;
				}
				}
			}
		}
	}

	private List<Microsoft.Office.Server.Search.Query.FullTextParseToken> LoadTokens(MatchCollection matches)
	{
		List<Microsoft.Office.Server.Search.Query.FullTextParseToken> list = new List<Microsoft.Office.Server.Search.Query.FullTextParseToken>(matches.Count + 1);
		foreach (Match match in matches)
		{
			string value = match.Groups["operator"].Value;
			string value2 = match.Groups["punct"].Value;
			string value3 = match.Groups["aggregate"].Value;
			string value4 = match.Groups["words"].Value;
			string value5 = match.Groups["phrase"].Value;
			string value6 = match.Groups["prefix"].Value;
			string value7 = match.Groups["term"].Value;
			Microsoft.Office.Server.Search.Query.FullTextParseToken fullTextParseToken = null;
			if (!string.IsNullOrEmpty(value))
			{
				switch (value)
				{
				case "AND":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.AND);
					break;
				case "OR":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.OR);
					break;
				case "NOT":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NOT);
					break;
				case "NEAR":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NEAR);
					break;
				}
			}
			else if (!string.IsNullOrEmpty(value2))
			{
				switch (value2)
				{
				case "(":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.LBracket);
					break;
				case ")":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(match.Value, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket);
					break;
				}
			}
			else if (!string.IsNullOrEmpty(value3))
			{
				string input = match.Groups["tlist"].Value.Trim();
				input = Regex.Replace(input, "\\s*,\\s*", ",");
				input = Regex.Replace(input, "\\s+", " ");
				switch (match.Groups["op"].Value)
				{
				case "ALL":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(input, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ALL);
					break;
				case "ANY":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(input, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ANY);
					break;
				case "NONE":
					fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(input, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NONE);
					break;
				}
			}
			else if (!string.IsNullOrEmpty(value4))
			{
				fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(value4, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.WORDS);
			}
			else if (!string.IsNullOrEmpty(value5))
			{
				string rawString = match.Groups["qvalue"].Value.Replace("\"\"", "\"");
				fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(rawString, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase, !string.IsNullOrEmpty(match.Groups["excluded"].Value), !string.IsNullOrEmpty(match.Groups["included"].Value));
			}
			else if (!string.IsNullOrEmpty(value6))
			{
				string value8 = match.Groups["pvalue"].Value;
				fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(value8, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix, !string.IsNullOrEmpty(match.Groups["excluded"].Value), !string.IsNullOrEmpty(match.Groups["included"].Value));
			}
			else if (!string.IsNullOrEmpty(value7))
			{
				string value9 = match.Groups["value"].Value;
				fullTextParseToken = new Microsoft.Office.Server.Search.Query.FullTextParseToken(value9, Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word, !string.IsNullOrEmpty(match.Groups["excluded"].Value), !string.IsNullOrEmpty(match.Groups["included"].Value));
			}
			if (fullTextParseToken != null)
			{
				list.Add(fullTextParseToken);
			}
		}
		CheckBracketParity(list);
		CheckInclusionsExclusions(list);
		list.Add(new Microsoft.Office.Server.Search.Query.FullTextParseToken("<EOT>", Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT));
		return list;
	}

	internal void NextToken()
	{
		m_currentTokenIndex++;
	}

	internal void ResetCurrentToken()
	{
		m_currentTokenIndex = 0;
	}
}
