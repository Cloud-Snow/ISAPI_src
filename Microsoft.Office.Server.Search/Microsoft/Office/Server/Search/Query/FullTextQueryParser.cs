using System;
using System.Linq;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;

namespace Microsoft.Office.Server.Search.Query;

internal sealed class FullTextQueryParser
{
	private Microsoft.Office.Server.Search.Query.FullTextQueryLexer m_lexer;

	private Microsoft.Office.Server.Search.Query.FullTextParseToken CurrentToken => m_lexer.CurrentToken;

	internal FullTextQueryParser(Microsoft.Office.Server.Search.Query.FullTextQueryLexer lexer)
	{
		m_lexer = lexer;
	}

	internal TreeNode CreateRestrictionTree()
	{
		return Start();
	}

	private void VerifyCondition(bool fCondition, string sComment)
	{
		if (!fCondition)
		{
			throw new InvalidOperationException(sComment);
		}
	}

	private void NextToken()
	{
		m_lexer.NextToken();
	}

	private TreeNode Start()
	{
		TreeNode result = null;
		if (CurrentToken.TokenType != Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT)
		{
			result = Expr(fTopLevel: true);
		}
		VerifyCondition(CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT, "Start: no EOT");
		return result;
	}

	private TreeNode Expr(bool fTopLevel)
	{
		GroupNode groupNode = null;
		TreeNode treeNode = null;
		while (CurrentToken.TokenType != Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT)
		{
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket)
			{
				if (!fTopLevel)
				{
					break;
				}
				NextToken();
			}
			TreeNode treeNode2 = Or();
			if (treeNode2 != null)
			{
				if (groupNode != null)
				{
					groupNode.AddNode(treeNode2);
				}
				else if (treeNode != null)
				{
					groupNode = new AndNode();
					groupNode.AddNode(treeNode);
					groupNode.AddNode(treeNode2);
					treeNode = null;
				}
				else
				{
					treeNode = treeNode2;
				}
			}
		}
		if (groupNode != null)
		{
			return groupNode;
		}
		return treeNode;
	}

	private TreeNode Or()
	{
		GroupNode groupNode = null;
		TreeNode treeNode = null;
		bool flag = false;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket:
				flag = true;
				continue;
			}
			TreeNode treeNode2 = And();
			if (treeNode2 != null)
			{
				if (groupNode != null)
				{
					groupNode.AddNode(treeNode2);
				}
				else if (treeNode != null)
				{
					groupNode = new OrNode();
					groupNode.AddNode(treeNode);
					groupNode.AddNode(treeNode2);
					treeNode = null;
				}
				else
				{
					treeNode = treeNode2;
				}
			}
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.OR)
			{
				NextToken();
			}
			else
			{
				flag = true;
			}
		}
		if (groupNode != null)
		{
			return groupNode;
		}
		return treeNode;
	}

	private TreeNode And()
	{
		GroupNode groupNode = null;
		TreeNode treeNode = null;
		bool flag = false;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket:
				flag = true;
				continue;
			}
			TreeNode treeNode2 = Not();
			if (treeNode2 != null)
			{
				if (groupNode != null)
				{
					groupNode.AddNode(treeNode2);
				}
				else if (treeNode != null)
				{
					groupNode = new AndNode();
					groupNode.AddNode(treeNode);
					groupNode.AddNode(treeNode2);
					treeNode = null;
				}
				else
				{
					treeNode = treeNode2;
				}
			}
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.AND)
			{
				NextToken();
			}
			else
			{
				flag = true;
			}
		}
		if (groupNode != null)
		{
			return groupNode;
		}
		return treeNode;
	}

	private TreeNode Not()
	{
		TreeNode result = null;
		Microsoft.Office.Server.Search.Query.FullTextParseTokenType tokenType = CurrentToken.TokenType;
		if (tokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NOT)
		{
			NextToken();
			TreeNode treeNode = Restr();
			if (treeNode != null)
			{
				if (treeNode.GetType() == typeof(NotNode))
				{
					NotNode notNode = treeNode as NotNode;
					result = notNode.Node;
				}
				else
				{
					NotNode notNode2 = new NotNode();
					notNode2.Node = treeNode;
					result = notNode2;
				}
			}
		}
		else
		{
			result = Restr();
		}
		return result;
	}

	private TreeNode Restr()
	{
		TreeNode result = null;
		switch (CurrentToken.TokenType)
		{
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.LBracket:
			NextToken();
			result = Expr(fTopLevel: false);
			VerifyCondition(CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket || CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.EOT, "Restr: unexpected token after Expr");
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket)
			{
				NextToken();
			}
			break;
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.WORDS:
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word:
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase:
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix:
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase)
			{
				StringNode stringNode = new StringNode(CurrentToken.RawString);
				stringNode.Mode = StringNode.StringOperatorMode.Phrase;
				result = stringNode;
				NextToken();
			}
			else
			{
				result = Near();
			}
			break;
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ALL:
			result = AllAny(Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ALL);
			break;
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ANY:
			result = AllAny(Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ANY);
			break;
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NONE:
			result = None();
			break;
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NEAR:
			throw new InvalidOperationException("Invalid restriction");
		}
		return result;
	}

	private TreeNode CollectTList(WordsNode parentNode)
	{
		NextToken();
		VerifyCondition(CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.LBracket, "Invalid TList grammar - no LBracket");
		do
		{
			NextToken();
			StringNode stringNode = new StringNode(CurrentToken.RawString);
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word:
				stringNode.Mode = StringNode.StringOperatorMode.And;
				break;
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase:
				stringNode.Mode = StringNode.StringOperatorMode.Phrase;
				break;
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix:
				stringNode.Mode = StringNode.StringOperatorMode.And;
				stringNode.Wildcard = true;
				break;
			case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket:
				stringNode = null;
				break;
			default:
				throw new InvalidOperationException("Invalid TList grammar - unknown token");
			}
			if (stringNode != null)
			{
				if (parentNode.PrimaryNode == null)
				{
					parentNode.PrimaryNode = stringNode;
				}
				else
				{
					parentNode.AddSecondaryNode(stringNode);
				}
			}
		}
		while (CurrentToken.TokenType != Microsoft.Office.Server.Search.Query.FullTextParseTokenType.RBracket);
		NextToken();
		TreeNode result = parentNode;
		int num = 0;
		if (parentNode.PrimaryNode != null)
		{
			num = 1 + parentNode.SecondaryNodes.Count();
		}
		switch (num)
		{
		case 0:
			result = null;
			break;
		case 1:
			result = parentNode.PrimaryNode;
			break;
		}
		return result;
	}

	private TreeNode None()
	{
		VerifyCondition(CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NONE, "Invalid restriction - NONE token is expected");
		NotNode notNode = null;
		if (!string.IsNullOrEmpty(CurrentToken.RawString))
		{
			notNode = new NotNode();
			StringNode stringNode = new StringNode(CurrentToken.RawString);
			stringNode.Mode = StringNode.StringOperatorMode.Or;
			notNode.Node = stringNode;
		}
		NextToken();
		return notNode;
	}

	private TreeNode AllAny(Microsoft.Office.Server.Search.Query.FullTextParseTokenType op)
	{
		VerifyCondition(op == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ALL || op == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ANY, "Invalid grammar - ANY or ALL tokens are expected");
		StringNode stringNode = null;
		if (!string.IsNullOrEmpty(CurrentToken.RawString))
		{
			stringNode = new StringNode(CurrentToken.RawString);
			if (op == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.ALL)
			{
				stringNode.Mode = StringNode.StringOperatorMode.And;
			}
			else
			{
				stringNode.Mode = StringNode.StringOperatorMode.Or;
			}
		}
		NextToken();
		return stringNode;
	}

	private TreeNode Words()
	{
		VerifyCondition(CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.WORDS, "Invalid grammar - WORDS token is expected");
		WordsNode parentNode = new WordsNode();
		return CollectTList(parentNode);
	}

	private TreeNode TailNear(TreeNode firstNearNode)
	{
		VerifyCondition(firstNearNode.GetType() == typeof(StringNode) || firstNearNode.GetType() == typeof(WordsNode), "Invalid TailNear");
		OnearNode onearNode = new OnearNode();
		onearNode.ExtraTermsAllowed = 8;
		onearNode.PrimaryNode = firstNearNode;
		while (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NEAR)
		{
			NextToken();
			TreeNode treeNode = STerm();
			VerifyCondition(treeNode.GetType() == typeof(StringNode) || treeNode.GetType() == typeof(WordsNode), "Invalid TailNear 2");
			onearNode.AddSecondaryNode(treeNode);
		}
		return onearNode;
	}

	private TreeNode Near()
	{
		TreeNode treeNode = STerm();
		if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.NEAR)
		{
			return TailNear(treeNode);
		}
		return treeNode;
	}

	private void TailWord(StringNode textNode)
	{
		NextToken();
		if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word)
		{
			while (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word)
			{
				textNode.Text = textNode.Text + " " + CurrentToken.RawString;
				NextToken();
			}
		}
	}

	private TreeNode STerm()
	{
		TreeNode result;
		switch (CurrentToken.TokenType)
		{
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Word:
		{
			StringNode stringNode3 = new StringNode(CurrentToken.RawString);
			stringNode3.Mode = StringNode.StringOperatorMode.And;
			if (!CurrentToken.Excluded)
			{
				TailWord(stringNode3);
			}
			else
			{
				NextToken();
			}
			result = stringNode3;
			break;
		}
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Phrase:
		{
			StringNode stringNode2 = new StringNode(CurrentToken.RawString);
			stringNode2.Mode = StringNode.StringOperatorMode.Phrase;
			result = stringNode2;
			NextToken();
			break;
		}
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.Prefix:
		{
			StringNode stringNode = new StringNode(CurrentToken.RawString);
			stringNode.Mode = StringNode.StringOperatorMode.And;
			stringNode.Wildcard = true;
			result = stringNode;
			NextToken();
			break;
		}
		case Microsoft.Office.Server.Search.Query.FullTextParseTokenType.WORDS:
			result = Words();
			break;
		default:
			throw new InvalidOperationException("Invalid STerm");
		}
		return result;
	}
}
