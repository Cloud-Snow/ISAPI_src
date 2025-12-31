using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query.Pipeline;

namespace Microsoft.Office.Server.Search.Query;

internal sealed class KeywordQueryLexer
{
	private static readonly string s_strParseReg = "(?<rw>\\b((AND)|(OR)|(NOT))\\b)|(?<punct>\\(|\\))|(((WORDS)|(ALL)|(ANY)|(NONE))\\([^\\)]*\\))|(?<ci>((?<excluded>-)|\\+)?((?<property>\\w+)|\"(?<property>[^\"]+)\")(?<op>(<>)|(>=)|(<=)|:|=|>|<)(\"(?<qvalue>((\"\")|[^\"])+)\"|(?<value>[^\\s\\(\\)]+)))|(?<ci>\"((\"\")|[^\"])*\")|(?<ci>[^\\s\"\\(\\)]+)";

	private static readonly Regex s_parseReg = new Regex(s_strParseReg, RegexOptions.ExplicitCapture | RegexOptions.Compiled);

	private static readonly Regex s_logicalReg = new Regex("(\\b((AND)|(OR)|(NOT))\\b)|(\\(|\\))", RegexOptions.Compiled);

	private string m_keywords;

	private Guid m_searchServiceApplicationId;

	private string m_searchTerms;

	private int m_iCurrentTokenForProperties;

	private Microsoft.Office.Server.Search.Query.ParseToken m_currentTokenForProperties;

	private List<Microsoft.Office.Server.Search.Query.ParseToken> m_tokens;

	private int m_matchOccurrence;

	internal static string ParseRegexString => s_strParseReg;

	internal int TokenCount => m_tokens.Count - 1;

	internal string SearchTerms => m_searchTerms;

	internal Microsoft.Office.Server.Search.Query.ParseToken CurrentToken => m_currentTokenForProperties;

	internal KeywordQueryLexer(string keywords, ISchemaService schemaInfoGetter, Guid searchApplicationId)
	{
		Initialize(keywords, schemaInfoGetter, searchApplicationId);
	}

	private void Initialize(string keywords, ISchemaService schemaInfoGetter, Guid searchApplicationId)
	{
		m_keywords = keywords;
		if (searchApplicationId == Guid.Empty)
		{
			throw new ArgumentOutOfRangeException("searchApplicationId");
		}
		m_searchServiceApplicationId = searchApplicationId;
		MatchCollection matches = s_parseReg.Matches(keywords);
		m_tokens = LoadTokens(matches, schemaInfoGetter, searchApplicationId);
		CategorizeTokens(m_tokens);
		m_matchOccurrence = 0;
		string text = s_parseReg.Replace(m_keywords, ReplaceCC);
		if (string.IsNullOrEmpty(s_logicalReg.Replace(text, "").Trim()))
		{
			m_searchTerms = string.Empty;
		}
		else
		{
			m_searchTerms = text;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
		{
			string text2 = BuildPropertyConstrainsString();
			ULS.SendTraceTag(1684877872u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Keywords:{{{0}}} Terms:{{{1}}} Props:{{{2}}}", m_keywords, m_searchTerms, text2);
		}
		m_iCurrentTokenForProperties = -1;
		NextToken();
	}

	internal void NextToken()
	{
		while (m_iCurrentTokenForProperties + 1 < m_tokens.Count)
		{
			m_iCurrentTokenForProperties++;
			m_currentTokenForProperties = m_tokens[m_iCurrentTokenForProperties];
			if (m_currentTokenForProperties.TokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForProperties)
			{
				break;
			}
		}
	}

	private static Microsoft.Office.Server.Search.Query.ParseOperation ConvertToOp(string strOp)
	{
		Microsoft.Office.Server.Search.Query.ParseOperation result = Microsoft.Office.Server.Search.Query.ParseOperation.Colon;
		switch (strOp)
		{
		case ":":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.Colon;
			break;
		case "=":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.Equals;
			break;
		case "<>":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.NotEquals;
			break;
		case ">":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThan;
			break;
		case ">=":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThanEquals;
			break;
		case "<":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.LessThan;
			break;
		case "<=":
			result = Microsoft.Office.Server.Search.Query.ParseOperation.LessThanEquals;
			break;
		}
		return result;
	}

	private static List<Microsoft.Office.Server.Search.Query.ParseToken> LoadTokens(MatchCollection matches, ISchemaService schemaInfoGetter, Guid searchApplicationId)
	{
		List<Microsoft.Office.Server.Search.Query.ParseToken> list = new List<Microsoft.Office.Server.Search.Query.ParseToken>(matches.Count + 1);
		foreach (Match match in matches)
		{
			string value = match.Groups["property"].Value;
			string value2 = match.Groups["rw"].Value;
			string value3 = match.Groups["punct"].Value;
			Microsoft.Office.Server.Search.Query.ParseToken parseToken = null;
			if (!string.IsNullOrEmpty(value))
			{
				PropertyInformation propertyInformation = schemaInfoGetter.GetPropertyInformation(value, searchApplicationId);
				if (propertyInformation == null)
				{
					parseToken = new Microsoft.Office.Server.Search.Query.ParseTokenFreetext(match.Value);
				}
				else
				{
					string value4 = match.Groups["excluded"].Value;
					string value5 = match.Groups["op"].Value;
					string value6 = match.Groups["value"].Value;
					string value7 = match.Groups["qvalue"].Value;
					bool excluded = !string.IsNullOrEmpty(value4);
					Microsoft.Office.Server.Search.Query.ParseOperation op = ConvertToOp(value5);
					string text = null;
					Microsoft.Office.Server.Search.Query.ParseValueType type;
					if (!string.IsNullOrEmpty(value6))
					{
						type = Microsoft.Office.Server.Search.Query.ParseValueType.Value;
						string text2 = "\"";
						text = value6.Trim(text2.ToCharArray());
					}
					else
					{
						type = Microsoft.Office.Server.Search.Query.ParseValueType.QuotedValue;
						text = value7.Replace("\"\"", "\"");
					}
					parseToken = (string.IsNullOrEmpty(text) ? ((Microsoft.Office.Server.Search.Query.ParseToken)new Microsoft.Office.Server.Search.Query.ParseTokenFreetext(match.Value)) : ((Microsoft.Office.Server.Search.Query.ParseToken)new Microsoft.Office.Server.Search.Query.ParseTokenProperty(match.Value, excluded, value, propertyInformation, op, new Microsoft.Office.Server.Search.Query.ParseValue(type, text))));
				}
			}
			else
			{
				parseToken = (string.IsNullOrEmpty(value2) ? (string.IsNullOrEmpty(value3) ? new Microsoft.Office.Server.Search.Query.ParseTokenFreetext(match.Value) : (value3 switch
				{
					"(" => new Microsoft.Office.Server.Search.Query.ParseToken(match.Value, Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket), 
					")" => new Microsoft.Office.Server.Search.Query.ParseToken(match.Value, Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket), 
					_ => new Microsoft.Office.Server.Search.Query.ParseTokenFreetext(match.Value), 
				})) : (value2 switch
				{
					"AND" => new Microsoft.Office.Server.Search.Query.ParseToken(match.Value, Microsoft.Office.Server.Search.Query.ParseTokenType.AND), 
					"OR" => new Microsoft.Office.Server.Search.Query.ParseToken(match.Value, Microsoft.Office.Server.Search.Query.ParseTokenType.OR), 
					"NOT" => new Microsoft.Office.Server.Search.Query.ParseToken(match.Value, Microsoft.Office.Server.Search.Query.ParseTokenType.NOT), 
					_ => new Microsoft.Office.Server.Search.Query.ParseTokenFreetext(match.Value), 
				}));
			}
			list.Add(parseToken);
		}
		list.Add(new Microsoft.Office.Server.Search.Query.ParseToken("<EOT>", Microsoft.Office.Server.Search.Query.ParseTokenType.EOT));
		return list;
	}

	private static void CategorizeTokens(List<Microsoft.Office.Server.Search.Query.ParseToken> tokens)
	{
		int num = tokens.Count - 1;
		int num2 = 0;
		Microsoft.Office.Server.Search.Query.ParseTokenCategory parseTokenCategory = Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined;
		for (int num3 = num - 1; num3 >= 0; num3--)
		{
			Microsoft.Office.Server.Search.Query.ParseToken parseToken = tokens[num3];
			if (parseTokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined)
			{
				parseTokenCategory = parseToken.TokenCategory;
			}
			else if (num2 > 0)
			{
				if (parseToken.TokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined)
				{
					parseToken.TokenCategory = parseTokenCategory;
				}
				else if (parseToken.TokenCategory != parseTokenCategory)
				{
					throw new QueryMalformedException();
				}
			}
			else
			{
				switch (parseToken.TokenType)
				{
				case Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket:
				case Microsoft.Office.Server.Search.Query.ParseTokenType.Property:
				case Microsoft.Office.Server.Search.Query.ParseTokenType.Freetext:
					parseTokenCategory = parseToken.TokenCategory;
					break;
				default:
					parseToken.TokenCategory = parseTokenCategory;
					break;
				}
			}
			if (parseToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket)
			{
				num2++;
			}
			else if (parseToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket)
			{
				num2--;
			}
			if (num2 < 0)
			{
				throw new QueryMalformedException();
			}
			if (num2 > 10)
			{
				throw new QueryMalformedException();
			}
		}
		num2 = 0;
		parseTokenCategory = Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined;
		for (int i = 0; i < num; i++)
		{
			Microsoft.Office.Server.Search.Query.ParseToken parseToken2 = tokens[i];
			if (parseTokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined)
			{
				parseTokenCategory = parseToken2.TokenCategory;
			}
			else if (num2 > 0)
			{
				if (parseToken2.TokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined)
				{
					parseToken2.TokenCategory = parseTokenCategory;
				}
				else if (parseToken2.TokenCategory != parseTokenCategory)
				{
					throw new QueryMalformedException();
				}
			}
			else
			{
				switch (parseToken2.TokenType)
				{
				case Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket:
				case Microsoft.Office.Server.Search.Query.ParseTokenType.NOT:
				case Microsoft.Office.Server.Search.Query.ParseTokenType.Property:
				case Microsoft.Office.Server.Search.Query.ParseTokenType.Freetext:
					parseTokenCategory = parseToken2.TokenCategory;
					break;
				case Microsoft.Office.Server.Search.Query.ParseTokenType.OR:
					if (parseTokenCategory != parseToken2.TokenCategory)
					{
						throw new QueryMalformedException();
					}
					break;
				case Microsoft.Office.Server.Search.Query.ParseTokenType.AND:
					if (parseTokenCategory != parseToken2.TokenCategory)
					{
						parseTokenCategory = parseToken2.TokenCategory;
						parseToken2.TokenCategory = Microsoft.Office.Server.Search.Query.ParseTokenCategory.Ignored;
					}
					break;
				default:
					parseToken2.TokenCategory = parseTokenCategory;
					break;
				}
			}
			if (parseToken2.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket)
			{
				num2++;
			}
			else if (parseToken2.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket)
			{
				num2--;
			}
			if (num2 < 0)
			{
				throw new QueryMalformedException();
			}
			if (num2 > 10)
			{
				throw new QueryMalformedException();
			}
		}
	}

	private string ReplaceCC(Match match)
	{
		Microsoft.Office.Server.Search.Query.ParseToken parseToken = m_tokens[m_matchOccurrence];
		m_matchOccurrence++;
		if (parseToken.TokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForFreetext)
		{
			return match.Value;
		}
		return " ";
	}

	private string BuildPropertyConstrainsString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (Microsoft.Office.Server.Search.Query.ParseToken token in m_tokens)
		{
			if (token.TokenCategory == Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForProperties)
			{
				stringBuilder.Append(token.RawString);
				stringBuilder.Append(" ");
			}
		}
		return stringBuilder.ToString();
	}
}
