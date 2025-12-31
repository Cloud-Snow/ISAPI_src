using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql.SyntaxTree;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

internal class KqlQuerySyntaxBuilder : IAstNodeVisitor
{
	internal const string SubTreeQueryPropertyName = "SubTreeQuery";

	public const int DefaultTokenDistance = 8;

	private string AnnotatedQuery;

	public TreeNode Value { get; private set; }

	public KqlQuerySyntaxBuilder()
	{
		AnnotatedQuery = string.Empty;
	}

	public void Visit(AstAllNode astNode)
	{
		AndNode andNode = new AndNode();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" AND ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			andNode.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		andNode["SubTreeQuery"] = AnnotatedQuery;
		Value = andNode;
	}

	public void Visit(AstAndNode astNode)
	{
		AndNode andNode = new AndNode();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" AND ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			andNode.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		andNode["SubTreeQuery"] = AnnotatedQuery;
		Value = andNode;
	}

	public void Visit(AstImplicitNode astNode)
	{
		StringBuilder stringBuilder = new StringBuilder();
		GetCollapsedAndSortedOperands(astNode, StringNode.StringOperatorMode.And, out var nonPropertyNodes, out var propertyNodes);
		TreeNode inputTree = CreateTreeFromNonPropertyNodes(nonPropertyNodes);
		if (!string.IsNullOrEmpty(AnnotatedQuery))
		{
			stringBuilder.Append(AnnotatedQuery);
		}
		inputTree = CreateTreeFromPropertyNodes(inputTree, propertyNodes);
		if (!string.IsNullOrEmpty(AnnotatedQuery) && !string.IsNullOrEmpty(stringBuilder.ToString()))
		{
			stringBuilder.Append(" AND ");
			stringBuilder.Append(AnnotatedQuery);
		}
		Value = inputTree;
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		Value["SubTreeQuery"] = AnnotatedQuery;
	}

	public void Visit(AstAnyNode astNode)
	{
		OrNode orNode = new OrNode();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" OR ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			orNode.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		orNode["SubTreeQuery"] = AnnotatedQuery;
		Value = orNode;
	}

	public void Visit(AstArgumentsNode node)
	{
	}

	public void Visit(AstNoneNode astNode)
	{
		NotNode notNode = new NotNode();
		OrNode orNode = new OrNode();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" OR ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			orNode.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		stringBuilder.Insert(0, "NOT");
		AnnotatedQuery = stringBuilder.ToString();
		notNode.Node = orNode;
		notNode["SubTreeQuery"] = AnnotatedQuery;
		Value = notNode;
	}

	public void Visit(AstNearNode astNode)
	{
		int num = 8;
		if (astNode.MaxTokenDistance != null)
		{
			num = ParseInteger(astNode.MaxTokenDistance, "max token distance", astNode.ParameterPosition);
		}
		if (num < 0)
		{
			throw new ParseException(astNode.ParameterPosition, "Illegal negative value for max token distance: " + astNode.MaxTokenDistance);
		}
		NearNode nearNode = new NearNode();
		nearNode.ExtraTermsAllowed = num;
		NearNode nearNode2 = nearNode;
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append($" NEAR(n={num}) ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			if (!IsLegalProximityOperand(Value))
			{
				throw new ParseException(astNode.ParameterPosition, "Only terms, phrases, ANY-/OR-/NEAR-/WORDS-expressions may be used as operands for NEAR");
			}
			nearNode2.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		nearNode2["SubTreeQuery"] = AnnotatedQuery;
		Value = nearNode2;
	}

	public void Visit(AstOnearNode astNode)
	{
		int num = 8;
		if (astNode.MaxTokenDistance != null)
		{
			num = ParseInteger(astNode.MaxTokenDistance, "max token distance", astNode.ParameterPosition);
		}
		if (num < 0)
		{
			throw new ParseException(astNode.ParameterPosition, "Illegal negative value for max token distance: " + astNode.MaxTokenDistance);
		}
		OnearNode onearNode = new OnearNode();
		onearNode.ExtraTermsAllowed = 8;
		OnearNode onearNode2 = onearNode;
		StringBuilder stringBuilder = new StringBuilder();
		astNode.Operands[0].Accept(this);
		if (!IsLegalProximityOperand(Value))
		{
			throw new ParseException(astNode.ParameterPosition, "Only terms, phrases, ANY-/OR-/NEAR-/WORDS-expressions may be used as operands for ONEAR");
		}
		stringBuilder.Append(AnnotatedQuery);
		onearNode2.PrimaryNode = Value;
		for (int i = 1; i < astNode.Operands.Count; i++)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append($" ONEAR(n={num}) ");
			}
			AstNode astNode2 = astNode.Operands[i];
			astNode2.Accept(this);
			if (!IsLegalProximityOperand(Value))
			{
				throw new ParseException(astNode.ParameterPosition, "Only terms, phrases, ANY-/OR-/NEAR-/WORDS-expressions may be used as operands for ONEAR");
			}
			stringBuilder.Append(AnnotatedQuery);
			onearNode2.AddSecondaryNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		onearNode2["SubTreeQuery"] = AnnotatedQuery;
		Value = onearNode2;
	}

	public void Visit(AstOrNode astNode)
	{
		OrNode orNode = new OrNode();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (AstNode operand in astNode.Operands)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" OR ");
			}
			operand.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			orNode.AddNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		orNode["SubTreeQuery"] = AnnotatedQuery;
		Value = orNode;
	}

	public void Visit(AstNotNode astNode)
	{
		NotNode notNode = new NotNode();
		astNode.Operands[0].Accept(this);
		StringBuilder stringBuilder = new StringBuilder(AnnotatedQuery);
		stringBuilder.Insert(0, "NOT");
		AnnotatedQuery = stringBuilder.ToString();
		notNode.Node = Value;
		notNode["SubTreeQuery"] = AnnotatedQuery;
		Value = notNode;
	}

	public void Visit(AstPropertyNode astNode)
	{
		Value = new StringNode(astNode.TextValue);
		AnnotatedQuery = astNode.TextValue;
		Value["SubTreeQuery"] = AnnotatedQuery;
	}

	public void Visit(AstStringNode astNode)
	{
		Value = new StringNode(astNode.TextValue);
		AnnotatedQuery = astNode.TextValue;
		if (astNode.StringMode == StringNode.StringOperatorMode.Phrase && astNode.Quoted)
		{
			AnnotatedQuery = "\"" + AnnotatedQuery + "\"";
		}
		Value["SubTreeQuery"] = AnnotatedQuery;
	}

	public void Visit(AstWordsNode astNode)
	{
		WordsNode wordsNode = new WordsNode();
		StringBuilder stringBuilder = new StringBuilder();
		astNode.Operands[0].Accept(this);
		stringBuilder.Append(AnnotatedQuery);
		wordsNode.PrimaryNode = Value;
		for (int i = 1; i < astNode.Operands.Count; i++)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" OR ");
			}
			AstNode astNode2 = astNode.Operands[i];
			astNode2.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			wordsNode.AddSecondaryNode(Value);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		wordsNode["SubTreeQuery"] = AnnotatedQuery;
		Value = wordsNode;
	}

	public void Visit(AstXrankNode astNode)
	{
		throw new ParseException("The query contains XRANK operator and cannot be parsed");
	}

	private static TreeNode CreateAnd(TreeNode first, TreeNode second)
	{
		if (first == null)
		{
			return second;
		}
		if (second == null)
		{
			return first;
		}
		AndNode andNode = first as AndNode;
		if (andNode == null)
		{
			andNode = new AndNode();
			andNode.AddNode(first);
		}
		andNode.AddNode(second);
		return andNode;
	}

	private static void EncloseWithParantheses(StringBuilder str)
	{
		if (!string.IsNullOrEmpty(str.ToString().Trim()))
		{
			str.Insert(0, "(");
			str.Append(")");
		}
	}

	private void GetCollapsedAndSortedOperands(AstImplicitNode implNode, StringNode.StringOperatorMode mode, out List<AstNode> nonPropertyNodes, out List<AstPropertyNode> propertyNodes)
	{
		nonPropertyNodes = new List<AstNode>();
		propertyNodes = new List<AstPropertyNode>();
		List<AstNode> list = new List<AstNode>();
		List<AstNode> list2 = new List<AstNode>();
		foreach (AstNode operand in implNode.Operands)
		{
			if (!(operand is AstPropertyNode astPropertyNode))
			{
				if (!(operand is AstStringNode astStringNode))
				{
					list2.Add(operand);
				}
				else if (astStringNode.Qualified != QualifiedMode.None)
				{
					list.Add(operand);
				}
				else
				{
					list2.Add(operand);
				}
				continue;
			}
			int i;
			for (i = 0; i < propertyNodes.Count; i++)
			{
				AstPropertyNode astPropertyNode2 = propertyNodes[i];
				if (string.Compare(astPropertyNode.Name, astPropertyNode2.Name, StringComparison.OrdinalIgnoreCase) < 0)
				{
					break;
				}
			}
			propertyNodes.Insert(i, astPropertyNode);
		}
		nonPropertyNodes.AddRange(list2);
		nonPropertyNodes.AddRange(list);
	}

	private TreeNode CreateTreeFromNonPropertyNodes(List<AstNode> operands)
	{
		if (operands.Count == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		AstNode astNode = operands[0];
		astNode.Accept(this);
		if (!string.IsNullOrEmpty(AnnotatedQuery))
		{
			stringBuilder.Append(AnnotatedQuery);
		}
		TreeNode treeNode = Value;
		for (int i = 1; i < operands.Count; i++)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" AND ");
			}
			AstNode astNode2 = operands[i];
			astNode2.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			treeNode = CreateAnd(treeNode, Value);
			astNode = astNode2;
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		treeNode["SubTreeQuery"] = AnnotatedQuery;
		Value = treeNode;
		return treeNode;
	}

	private TreeNode CreateTreeFromPropertyNodes(TreeNode inputTree, List<AstPropertyNode> operands)
	{
		StringBuilder stringBuilder = new StringBuilder();
		TreeNode treeNode = inputTree;
		for (int i = 0; i < operands.Count; i++)
		{
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				stringBuilder.Append(" AND ");
			}
			AstPropertyNode astPropertyNode = operands[i];
			astPropertyNode.Accept(this);
			stringBuilder.Append(AnnotatedQuery);
			TreeNode value = Value;
			if (i == operands.Count - 1)
			{
				treeNode = CreateAnd(treeNode, value);
				break;
			}
			string name = astPropertyNode.Name;
			if (!operands[i + 1].Name.Equals(name))
			{
				treeNode = CreateAnd(treeNode, value);
				continue;
			}
			OrNode orNode = new OrNode();
			orNode.AddNode(value);
			do
			{
				if (!string.IsNullOrEmpty(stringBuilder.ToString()))
				{
					stringBuilder.Append(" OR ");
				}
				i++;
				astPropertyNode = operands[i];
				astPropertyNode.Accept(this);
				stringBuilder.Append(AnnotatedQuery);
				orNode.AddNode(Value);
			}
			while (i != operands.Count - 1 && operands[i + 1].Name.Equals(name));
			EncloseWithParantheses(stringBuilder);
			AnnotatedQuery = stringBuilder.ToString();
			orNode["SubTreeQuery"] = AnnotatedQuery;
			treeNode = CreateAnd(treeNode, orNode);
		}
		EncloseWithParantheses(stringBuilder);
		AnnotatedQuery = stringBuilder.ToString();
		treeNode["SubTreeQuery"] = AnnotatedQuery;
		return treeNode;
	}

	private int ParseInteger(string value, string name, int pos)
	{
		if (!int.TryParse(value, out var result))
		{
			throw new ParseException(pos, "Unable to parse '" + value + "' as an integer for " + name);
		}
		return result;
	}

	private static bool IsLegalProximityOperand(TreeNode node)
	{
		if (!(node is StringNode) && !(node is NearNode) && !(node is OrNode))
		{
			return node is WordsNode;
		}
		return true;
	}
}
