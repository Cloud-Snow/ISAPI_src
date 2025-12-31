using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Query;

internal sealed class KeywordQueryParser
{
	private static Dictionary<string, object> s_tblEqualsProps;

	private Microsoft.Office.Server.Search.Query.KeywordQueryLexerOld m_lexer;

	private Microsoft.Office.Server.Search.Query.ParseToken CurrentToken => m_lexer.CurrentToken;

	internal KeywordQueryParser(string keywords, SchemaInfoGetter schemaInfoGetter)
	{
		if (s_tblEqualsProps == null)
		{
			s_tblEqualsProps = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase) { { "Site", null } };
		}
		m_lexer = new Microsoft.Office.Server.Search.Query.KeywordQueryLexerOld(keywords, schemaInfoGetter);
	}

	internal void Parse(out Microsoft.Office.Server.Search.Query.Constraint richConstraints, out string searchTerms)
	{
		richConstraints = Start();
		searchTerms = m_lexer.SearchTerms;
		if (string.IsNullOrEmpty(searchTerms) && richConstraints == null && m_lexer.TokenCount > 0)
		{
			throw new QueryMalformedException();
		}
	}

	private void NextToken()
	{
		m_lexer.NextToken();
	}

	private Microsoft.Office.Server.Search.Query.Constraint Start()
	{
		return Expr(topLevel: true);
	}

	private Microsoft.Office.Server.Search.Query.Constraint Expr(bool topLevel)
	{
		Microsoft.Office.Server.Search.Query.ConstraintCollection constraintCollection = new Microsoft.Office.Server.Search.Query.AndConstraintCollection();
		Dictionary<string, Microsoft.Office.Server.Search.Query.OrConstraintCollection> dictionary = new Dictionary<string, Microsoft.Office.Server.Search.Query.OrConstraintCollection>(StringComparer.OrdinalIgnoreCase);
		while (CurrentToken.TokenType != Microsoft.Office.Server.Search.Query.ParseTokenType.EOT)
		{
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket)
			{
				if (!topLevel)
				{
					break;
				}
				NextToken();
			}
			Microsoft.Office.Server.Search.Query.Constraint constraint = Or();
			if (constraint == null)
			{
				continue;
			}
			string text = null;
			if (constraint is Microsoft.Office.Server.Search.Query.ContainsConstraint containsConstraint)
			{
				text = containsConstraint.Property;
			}
			else if (constraint is Microsoft.Office.Server.Search.Query.ValueConstraint valueConstraint)
			{
				text = valueConstraint.Property;
			}
			if (text != null)
			{
				if (!dictionary.ContainsKey(text))
				{
					dictionary.Add(text, new Microsoft.Office.Server.Search.Query.OrConstraintCollection());
				}
				dictionary[text].Add(constraint);
			}
			else
			{
				constraintCollection.Add(constraint);
			}
		}
		foreach (Microsoft.Office.Server.Search.Query.OrConstraintCollection value in dictionary.Values)
		{
			if (value.Count == 1)
			{
				constraintCollection.Add(value[0]);
			}
			else if (value.Count > 1)
			{
				constraintCollection.Add(value);
			}
		}
		if (constraintCollection.Count == 0)
		{
			return null;
		}
		if (constraintCollection.Count == 1)
		{
			return constraintCollection[0];
		}
		return constraintCollection;
	}

	private Microsoft.Office.Server.Search.Query.Constraint Or()
	{
		Microsoft.Office.Server.Search.Query.ConstraintCollection constraintCollection = new Microsoft.Office.Server.Search.Query.OrConstraintCollection();
		bool flag = false;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.ParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket:
				flag = true;
				continue;
			}
			Microsoft.Office.Server.Search.Query.Constraint constraint = And();
			if (constraint != null)
			{
				constraintCollection.Add(constraint);
			}
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.OR)
			{
				NextToken();
			}
			else
			{
				flag = true;
			}
		}
		if (constraintCollection.Count == 0)
		{
			return null;
		}
		if (constraintCollection.Count == 1)
		{
			return constraintCollection[0];
		}
		return constraintCollection;
	}

	private Microsoft.Office.Server.Search.Query.Constraint And()
	{
		Microsoft.Office.Server.Search.Query.ConstraintCollection constraintCollection = new Microsoft.Office.Server.Search.Query.AndConstraintCollection();
		bool flag = false;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.ParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket:
				flag = true;
				continue;
			}
			Microsoft.Office.Server.Search.Query.Constraint constraint = Not();
			if (constraint != null)
			{
				constraintCollection.Add(constraint);
			}
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.AND)
			{
				NextToken();
			}
			else
			{
				flag = true;
			}
		}
		if (constraintCollection.Count == 0)
		{
			return null;
		}
		if (constraintCollection.Count == 1)
		{
			return constraintCollection[0];
		}
		return constraintCollection;
	}

	private Microsoft.Office.Server.Search.Query.Constraint Not()
	{
		bool flag = false;
		if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.NOT)
		{
			flag = true;
			NextToken();
		}
		Microsoft.Office.Server.Search.Query.Constraint constraint = Restr();
		if (flag && constraint != null)
		{
			return new Microsoft.Office.Server.Search.Query.NotConstraint(constraint);
		}
		return constraint;
	}

	private static Microsoft.Office.Server.Search.Query.Constraint CreateConstraintForColonRestriction(Microsoft.Office.Server.Search.Query.ParseTokenProperty tokenProperty)
	{
		Microsoft.Office.Server.Search.Query.Constraint constraint = null;
		ushort num = (ushort)(tokenProperty.DBTYPE & 0xBFFF & 0xEFFF);
		if (num == 130 && (tokenProperty.Flags & 0x100) != 0 && !s_tblEqualsProps.ContainsKey(tokenProperty.Property))
		{
			if (tokenProperty.Value.Type == Microsoft.Office.Server.Search.Query.ParseValueType.QuotedValue)
			{
				string value = tokenProperty.Value.Value;
				constraint = ((value.Length <= 0 || value[value.Length - 1] != '*') ? new Microsoft.Office.Server.Search.Query.ContainsConstraint(tokenProperty.Property, value, Microsoft.Office.Server.Search.Query.ContainsBehavior.Exact) : new Microsoft.Office.Server.Search.Query.ContainsConstraint(tokenProperty.Property, value.Remove(value.Length - 1), Microsoft.Office.Server.Search.Query.ContainsBehavior.Prefix));
			}
			else
			{
				constraint = new Microsoft.Office.Server.Search.Query.ContainsConstraint(tokenProperty.Property, tokenProperty.Value.Value, Microsoft.Office.Server.Search.Query.ContainsBehavior.Prefix);
			}
			if (tokenProperty.Excluded)
			{
				constraint = new Microsoft.Office.Server.Search.Query.NotConstraint(constraint);
			}
		}
		else
		{
			string value2 = tokenProperty.Value.Value;
			if (num != 130 || (tokenProperty.Flags & 0x400) != 0 || (tokenProperty.Flags & 0x200) == 0 || value2.Length <= 0 || value2[value2.Length - 1] != '*')
			{
				constraint = ((!tokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.EqualsConstraint(tokenProperty.Property, value2)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.NotEqualsConstraint(tokenProperty.Property, value2)));
			}
			else
			{
				string value3 = value2.Remove(value2.Length - 1).Replace("%", "%%") + "%";
				constraint = new Microsoft.Office.Server.Search.Query.ContainsConstraint(tokenProperty.Property, value3, Microsoft.Office.Server.Search.Query.ContainsBehavior.Like);
				if (tokenProperty.Excluded)
				{
					constraint = new Microsoft.Office.Server.Search.Query.NotConstraint(constraint);
				}
			}
		}
		return constraint;
	}

	private Microsoft.Office.Server.Search.Query.Constraint Restr()
	{
		Microsoft.Office.Server.Search.Query.Constraint result = null;
		switch (CurrentToken.TokenType)
		{
		case Microsoft.Office.Server.Search.Query.ParseTokenType.Property:
		{
			Microsoft.Office.Server.Search.Query.ParseTokenProperty parseTokenProperty = (Microsoft.Office.Server.Search.Query.ParseTokenProperty)CurrentToken;
			switch (parseTokenProperty.Op)
			{
			case Microsoft.Office.Server.Search.Query.ParseOperation.Colon:
				result = CreateConstraintForColonRestriction(parseTokenProperty);
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.Equals:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.EqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.NotEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.NotEquals:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.NotEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.EqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThan:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.GreaterThanConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.LessThanEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThanEquals:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.GreaterThanEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.LessThanConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.LessThan:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.LessThanConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.GreaterThanEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			case Microsoft.Office.Server.Search.Query.ParseOperation.LessThanEquals:
				result = ((!parseTokenProperty.Excluded) ? ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.LessThanEqualsConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)) : ((Microsoft.Office.Server.Search.Query.ValueConstraint)new Microsoft.Office.Server.Search.Query.GreaterThanConstraint(parseTokenProperty.Property, parseTokenProperty.Value.Value)));
				break;
			}
			NextToken();
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket:
			NextToken();
			result = Expr(topLevel: false);
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket)
			{
				NextToken();
			}
			break;
		default:
			result = null;
			break;
		}
		return result;
	}
}
