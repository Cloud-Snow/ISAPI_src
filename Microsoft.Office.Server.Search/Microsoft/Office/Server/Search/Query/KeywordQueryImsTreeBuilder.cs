using System;
using System.Collections.Generic;
using Microsoft.Ceres.Evaluation.Operators.Expressions.BuiltIn;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.SS14ImsLookup;

namespace Microsoft.Office.Server.Search.Query;

internal sealed class KeywordQueryImsTreeBuilder
{
	private enum RangeNodeType
	{
		Int,
		Double,
		DateTime
	}

	private class RangeNodeValues
	{
		public string Start { get; set; }

		public string End { get; set; }

		public bool StartInclusive { get; set; }

		public bool EndInclusive { get; set; }

		public RangeNodeType NodeType { get; set; }
	}

	private class TreeNodeHelper
	{
		public static TreeNode CreateRangeNode(int start, int end, bool startInclusive, bool endInclusive)
		{
			RangeNode<int> rangeNode = new RangeNode<int>();
			rangeNode.Start = start;
			rangeNode.End = end;
			rangeNode.StartInclusive = startInclusive;
			rangeNode.EndInclusive = endInclusive;
			return rangeNode;
		}

		public static TreeNode CreateRangeNode(double start, double end, bool startInclusive, bool endInclusive)
		{
			RangeNode<double> rangeNode = new RangeNode<double>();
			rangeNode.Start = start;
			rangeNode.End = end;
			rangeNode.StartInclusive = startInclusive;
			rangeNode.EndInclusive = endInclusive;
			return rangeNode;
		}

		public static TreeNode CreateRangeNode(DateTime start, DateTime end, bool startInclusive, bool endInclusive)
		{
			RangeNode<DateTime> rangeNode = new RangeNode<DateTime>();
			rangeNode.Start = start;
			rangeNode.End = end;
			rangeNode.StartInclusive = startInclusive;
			rangeNode.EndInclusive = endInclusive;
			return rangeNode;
		}

		public static TreeNode CreateStringNode(string text, StringNode.StringOperatorMode mode, int weight, bool enableLinguistics)
		{
			StringNode stringNode = new StringNode(text);
			stringNode.Mode = mode;
			stringNode.Weight = weight;
			stringNode.Linguistics = enableLinguistics;
			return stringNode;
		}

		public static ScopeNode CreateScopeNode(string propertyName)
		{
			return new ScopeNode(propertyName);
		}

		public static TreeNode AddNotNodeAsParent(TreeNode childNode)
		{
			NotNode notNode = CreateNotNode();
			AddChild(notNode, childNode);
			return notNode;
		}

		public static NotNode CreateNotNode()
		{
			return new NotNode();
		}

		public static AndNode CreateAndNode()
		{
			return new AndNode();
		}

		public static OrNode CreateOrNode()
		{
			return new OrNode();
		}

		public static void AddChild(GroupNode parent, TreeNode newChild)
		{
			if (parent == null)
			{
				throw new ArgumentNullException("parent");
			}
			parent.AddNode(newChild);
		}

		public static void AddChild(UnaryNode parent, TreeNode newChild)
		{
			if (parent == null)
			{
				throw new ArgumentNullException("parent");
			}
			parent.Node = newChild;
		}

		public static bool TryGetPropertyFromPropertyRestrictionSubtree(TreeNode node, out string propertyName)
		{
			TreeNode treeNode = node;
			propertyName = null;
			if (treeNode is NotNode notNode)
			{
				treeNode = notNode.FirstChild;
			}
			if (treeNode is ScopeNode scopeNode)
			{
				propertyName = scopeNode.Scope;
				return true;
			}
			return false;
		}
	}

	private const string ScopeManagedPropertyName = "Scope";

	private const string SiteManagedPropertyName = "Site";

	private const string SiteFieldName = "Site";

	private const string DuplicatesManagedPropertyName = "Duplicates";

	private Microsoft.Office.Server.Search.Query.KeywordQueryLexer m_lexer;

	private Guid m_siteId;

	private Guid m_searchServiceApplicationId;

	private SearchServiceApplication m_SearchApplicaton;

	private bool m_duplicatesQuery;

	internal bool DuplicatesQuery
	{
		get
		{
			return m_duplicatesQuery;
		}
		set
		{
			m_duplicatesQuery = value;
		}
	}

	private Microsoft.Office.Server.Search.Query.ParseToken CurrentToken => m_lexer.CurrentToken;

	internal KeywordQueryImsTreeBuilder(string keywords, ISchemaService schemaInfoGetter, Guid searchApplicationId, Guid siteId)
	{
		m_searchServiceApplicationId = searchApplicationId;
		m_siteId = siteId;
		m_lexer = new Microsoft.Office.Server.Search.Query.KeywordQueryLexer(keywords, schemaInfoGetter, searchApplicationId);
	}

	internal void Parse(out TreeNode queryTree, out string searchTerms)
	{
		queryTree = Start();
		searchTerms = m_lexer.SearchTerms;
		if (string.IsNullOrEmpty(searchTerms) && queryTree == null && m_lexer.TokenCount > 0)
		{
			throw new QueryMalformedException();
		}
	}

	internal static TreeNode CombineRestrictionTreesWithAndNode(TreeNode subtree1, TreeNode subtree2)
	{
		if (subtree1 == null)
		{
			return subtree2;
		}
		if (subtree2 == null)
		{
			return subtree1;
		}
		if (subtree2 is AndNode parent)
		{
			TreeNodeHelper.AddChild(parent, subtree1);
			return subtree2;
		}
		if (subtree1 is AndNode parent2)
		{
			TreeNodeHelper.AddChild(parent2, subtree2);
			return subtree1;
		}
		AndNode andNode = TreeNodeHelper.CreateAndNode();
		TreeNodeHelper.AddChild(andNode, subtree1);
		TreeNodeHelper.AddChild(andNode, subtree2);
		return andNode;
	}

	internal static TreeNode CombineRestrictionTreesWithAnyNode(TreeNode subtree1, TreeNode subtree2)
	{
		if (subtree1 == null)
		{
			return subtree2;
		}
		if (subtree2 == null)
		{
			return subtree1;
		}
		if (subtree2 is OrNode parent)
		{
			TreeNodeHelper.AddChild(parent, subtree1);
			return subtree2;
		}
		if (subtree1 is OrNode parent2)
		{
			TreeNodeHelper.AddChild(parent2, subtree2);
			return subtree1;
		}
		OrNode orNode = TreeNodeHelper.CreateOrNode();
		TreeNodeHelper.AddChild(orNode, subtree1);
		TreeNodeHelper.AddChild(orNode, subtree2);
		return orNode;
	}

	private static TreeNode CreateRestrictionTreeForFreeTextPart(string freeTextTerms)
	{
		if (string.IsNullOrEmpty(freeTextTerms))
		{
			return null;
		}
		Microsoft.Office.Server.Search.Query.FullTextQueryLexer lexer = new Microsoft.Office.Server.Search.Query.FullTextQueryLexer(freeTextTerms, 10);
		Microsoft.Office.Server.Search.Query.FullTextQueryParser fullTextQueryParser = new Microsoft.Office.Server.Search.Query.FullTextQueryParser(lexer);
		return fullTextQueryParser.CreateRestrictionTree();
	}

	private static TreeNode CreateLeafNode(Microsoft.Office.Server.Search.Query.ParseTokenProperty tokenProperty)
	{
		switch (PropertyInformation.GetManagedTypeFromType(tokenProperty.PropertyInformation.Type))
		{
		case ManagedDataType.Decimal:
		{
			NumericNode<float> numericNode3 = new NumericNode<float>();
			numericNode3.Value = float.Parse(tokenProperty.Value.Value);
			return numericNode3;
		}
		case ManagedDataType.Integer:
		{
			NumericNode<int> numericNode2 = new NumericNode<int>();
			numericNode2.Value = int.Parse(tokenProperty.Value.Value);
			return numericNode2;
		}
		case ManagedDataType.DateTime:
		{
			NumericNode<DateTime> numericNode = new NumericNode<DateTime>();
			numericNode.Value = DateTime.Parse(tokenProperty.Value.Value);
			return numericNode;
		}
		default:
		{
			StringNode.StringOperatorMode stringNodeMode = GetStringNodeMode(tokenProperty);
			return TreeNodeHelper.CreateStringNode(tokenProperty.Value.Value, stringNodeMode, 0, enableLinguistics: false);
		}
		}
	}

	private TreeNode CreatePropertySubtree(Microsoft.Office.Server.Search.Query.ParseTokenProperty tokenProperty)
	{
		if (tokenProperty == null)
		{
			return null;
		}
		TreeNode result = null;
		bool flag = (tokenProperty.Excluded && (tokenProperty.Op == Microsoft.Office.Server.Search.Query.ParseOperation.Equals || tokenProperty.Op == Microsoft.Office.Server.Search.Query.ParseOperation.Colon)) || (!tokenProperty.Excluded && tokenProperty.Op == Microsoft.Office.Server.Search.Query.ParseOperation.NotEquals);
		if (tokenProperty.PropertyInformation.Name.Equals("Scope", StringComparison.OrdinalIgnoreCase))
		{
			result = CreateGeneralScopeFilter(tokenProperty.Value.Value, m_siteId);
			if (flag)
			{
				result = TreeNodeHelper.AddNotNodeAsParent(result);
			}
			return result;
		}
		if (tokenProperty.PropertyInformation.Name.Equals("Site", StringComparison.OrdinalIgnoreCase))
		{
			result = CreateSiteFilter(tokenProperty.Value.Value);
			if (flag)
			{
				result = TreeNodeHelper.AddNotNodeAsParent(result);
			}
			return result;
		}
		if (tokenProperty.PropertyInformation.Name.Equals("Duplicates", StringComparison.OrdinalIgnoreCase))
		{
			DuplicatesQuery = true;
		}
		ScopeNode scopeNode = TreeNodeHelper.CreateScopeNode(tokenProperty.PropertyInformation.Name);
		RangeNodeValues rangeNodeValues = null;
		switch (tokenProperty.Op)
		{
		case Microsoft.Office.Server.Search.Query.ParseOperation.Colon:
		case Microsoft.Office.Server.Search.Query.ParseOperation.Equals:
		case Microsoft.Office.Server.Search.Query.ParseOperation.NotEquals:
		{
			TreeNode treeNode = null;
			treeNode = CreateLeafNode(tokenProperty);
			TreeNodeHelper.AddChild(scopeNode, treeNode);
			result = scopeNode;
			if (flag)
			{
				result = TreeNodeHelper.AddNotNodeAsParent(scopeNode);
			}
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThan:
		{
			RangeNodeValues rangeNodeValues4 = new RangeNodeValues();
			rangeNodeValues4.StartInclusive = false;
			rangeNodeValues4.EndInclusive = tokenProperty.Excluded;
			rangeNodeValues4.Start = ((!tokenProperty.Excluded) ? tokenProperty.Value.Value : string.Empty);
			rangeNodeValues4.End = ((!tokenProperty.Excluded) ? string.Empty : tokenProperty.Value.Value);
			rangeNodeValues4.NodeType = GetRangeNodeType(tokenProperty.PropertyInformation);
			rangeNodeValues = rangeNodeValues4;
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseOperation.GreaterThanEquals:
		{
			RangeNodeValues rangeNodeValues5 = new RangeNodeValues();
			rangeNodeValues5.StartInclusive = !tokenProperty.Excluded;
			rangeNodeValues5.EndInclusive = false;
			rangeNodeValues5.Start = ((!tokenProperty.Excluded) ? tokenProperty.Value.Value : string.Empty);
			rangeNodeValues5.End = ((!tokenProperty.Excluded) ? string.Empty : tokenProperty.Value.Value);
			rangeNodeValues5.NodeType = GetRangeNodeType(tokenProperty.PropertyInformation);
			rangeNodeValues = rangeNodeValues5;
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseOperation.LessThan:
		{
			RangeNodeValues rangeNodeValues3 = new RangeNodeValues();
			rangeNodeValues3.StartInclusive = tokenProperty.Excluded;
			rangeNodeValues3.EndInclusive = false;
			rangeNodeValues3.Start = (tokenProperty.Excluded ? tokenProperty.Value.Value : string.Empty);
			rangeNodeValues3.End = (tokenProperty.Excluded ? string.Empty : tokenProperty.Value.Value);
			rangeNodeValues3.NodeType = GetRangeNodeType(tokenProperty.PropertyInformation);
			rangeNodeValues = rangeNodeValues3;
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseOperation.LessThanEquals:
		{
			RangeNodeValues rangeNodeValues2 = new RangeNodeValues();
			rangeNodeValues2.StartInclusive = false;
			rangeNodeValues2.EndInclusive = !tokenProperty.Excluded;
			rangeNodeValues2.Start = (tokenProperty.Excluded ? tokenProperty.Value.Value : string.Empty);
			rangeNodeValues2.End = (tokenProperty.Excluded ? string.Empty : tokenProperty.Value.Value);
			rangeNodeValues2.NodeType = GetRangeNodeType(tokenProperty.PropertyInformation);
			rangeNodeValues = rangeNodeValues2;
			break;
		}
		}
		if (rangeNodeValues == null)
		{
			return result;
		}
		TreeNode treeNode2 = null;
		switch (rangeNodeValues.NodeType)
		{
		case RangeNodeType.Int:
			treeNode2 = TreeNodeHelper.CreateRangeNode(string.IsNullOrEmpty(rangeNodeValues.Start) ? int.MinValue : int.Parse(rangeNodeValues.Start), string.IsNullOrEmpty(rangeNodeValues.End) ? int.MaxValue : int.Parse(rangeNodeValues.End), rangeNodeValues.StartInclusive, rangeNodeValues.EndInclusive);
			break;
		case RangeNodeType.Double:
			treeNode2 = TreeNodeHelper.CreateRangeNode(string.IsNullOrEmpty(rangeNodeValues.Start) ? double.MinValue : double.Parse(rangeNodeValues.Start), string.IsNullOrEmpty(rangeNodeValues.End) ? double.MaxValue : double.Parse(rangeNodeValues.End), rangeNodeValues.StartInclusive, rangeNodeValues.EndInclusive);
			break;
		case RangeNodeType.DateTime:
			treeNode2 = TreeNodeHelper.CreateRangeNode(string.IsNullOrEmpty(rangeNodeValues.Start) ? DateTime.MinValue : DateTime.Parse(rangeNodeValues.Start), string.IsNullOrEmpty(rangeNodeValues.End) ? DateTime.MaxValue : DateTime.Parse(rangeNodeValues.End), rangeNodeValues.StartInclusive, rangeNodeValues.EndInclusive);
			break;
		}
		if (treeNode2 != null)
		{
			TreeNodeHelper.AddChild(scopeNode, treeNode2);
			result = scopeNode;
		}
		return result;
	}

	private static RangeNodeType GetRangeNodeType(PropertyInformation propertyInformation)
	{
		return PropertyInformation.GetManagedTypeFromType(propertyInformation.Type) switch
		{
			ManagedDataType.DateTime => RangeNodeType.DateTime, 
			ManagedDataType.Integer => RangeNodeType.Int, 
			ManagedDataType.Decimal => RangeNodeType.Double, 
			_ => throw new QueryMalformedException(), 
		};
	}

	private static StringNode.StringOperatorMode GetStringNodeMode(Microsoft.Office.Server.Search.Query.ParseTokenProperty tokenProperty)
	{
		Microsoft.Office.Server.Search.Query.ParseValueType type = tokenProperty.Value.Type;
		if (type == Microsoft.Office.Server.Search.Query.ParseValueType.QuotedValue)
		{
			return StringNode.StringOperatorMode.Phrase;
		}
		return StringNode.StringOperatorMode.And;
	}

	private void NextToken()
	{
		m_lexer.NextToken();
	}

	private TreeNode Start()
	{
		TreeNode subtree = Expr(topLevel: true);
		TreeNode subtree2 = CreateRestrictionTreeForFreeTextPart(m_lexer.SearchTerms);
		return CombineRestrictionTreesWithAndNode(subtree2, subtree);
	}

	private TreeNode Expr(bool topLevel)
	{
		AndNode andNode = TreeNodeHelper.CreateAndNode();
		Dictionary<string, OrNode> dictionary = new Dictionary<string, OrNode>(StringComparer.OrdinalIgnoreCase);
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
			TreeNode treeNode = Or();
			if (treeNode == null)
			{
				continue;
			}
			string propertyName = null;
			if (TreeNodeHelper.TryGetPropertyFromPropertyRestrictionSubtree(treeNode, out propertyName) && propertyName != null)
			{
				if (!dictionary.ContainsKey(propertyName))
				{
					dictionary.Add(propertyName, TreeNodeHelper.CreateOrNode());
				}
				TreeNodeHelper.AddChild(dictionary[propertyName], treeNode);
			}
			else
			{
				TreeNodeHelper.AddChild(andNode, treeNode);
			}
		}
		foreach (OrNode value in dictionary.Values)
		{
			if (value.FirstChild != null)
			{
				if (value.FirstChild.NextSibling == null)
				{
					TreeNodeHelper.AddChild(andNode, value.FirstChild);
				}
				else
				{
					TreeNodeHelper.AddChild(andNode, value);
				}
			}
		}
		if (andNode.FirstChild == null)
		{
			return null;
		}
		if (andNode.FirstChild.NextSibling == null)
		{
			return andNode.FirstChild;
		}
		return andNode;
	}

	private TreeNode Or()
	{
		OrNode orNode = TreeNodeHelper.CreateOrNode();
		bool flag = false;
		int num = 0;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.ParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket:
				flag = true;
				continue;
			}
			TreeNode treeNode = And();
			if (treeNode != null)
			{
				TreeNodeHelper.AddChild(orNode, treeNode);
				num++;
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
		return num switch
		{
			0 => null, 
			1 => orNode.FirstChild, 
			_ => orNode, 
		};
	}

	private TreeNode And()
	{
		AndNode andNode = TreeNodeHelper.CreateAndNode();
		bool flag = false;
		int num = 0;
		while (!flag)
		{
			switch (CurrentToken.TokenType)
			{
			case Microsoft.Office.Server.Search.Query.ParseTokenType.EOT:
			case Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket:
				flag = true;
				continue;
			}
			TreeNode treeNode = Not();
			if (treeNode != null)
			{
				TreeNodeHelper.AddChild(andNode, treeNode);
				num++;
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
		return num switch
		{
			0 => null, 
			1 => andNode.FirstChild, 
			_ => andNode, 
		};
	}

	private TreeNode Not()
	{
		bool flag = false;
		if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.NOT)
		{
			flag = true;
			NextToken();
		}
		TreeNode treeNode = Restr();
		if (flag && treeNode != null)
		{
			return TreeNodeHelper.AddNotNodeAsParent(treeNode);
		}
		return treeNode;
	}

	private TreeNode Restr()
	{
		TreeNode treeNode = null;
		switch (CurrentToken.TokenType)
		{
		case Microsoft.Office.Server.Search.Query.ParseTokenType.Property:
		{
			Microsoft.Office.Server.Search.Query.ParseTokenProperty tokenProperty = (Microsoft.Office.Server.Search.Query.ParseTokenProperty)CurrentToken;
			treeNode = CreatePropertySubtree(tokenProperty);
			NextToken();
			break;
		}
		case Microsoft.Office.Server.Search.Query.ParseTokenType.LBracket:
			NextToken();
			treeNode = Expr(topLevel: false);
			if (CurrentToken.TokenType == Microsoft.Office.Server.Search.Query.ParseTokenType.RBracket)
			{
				NextToken();
			}
			break;
		default:
			treeNode = null;
			break;
		}
		return treeNode;
	}

	internal TreeNode CreateGeneralScopeFilter(string scopeName, Guid siteId)
	{
		SearchServiceApplication searchServiceApplication = GetSearchServiceApplication();
		if (searchServiceApplication == null)
		{
			ULS.SendTraceTag(538718u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "KeywordQueryImsTreeBuilder::CreateGeneralScopeFilter Unable to retrieve SearchServiceApplication");
			return null;
		}
		Microsoft.Office.Server.Search.Query.ScopeCache scopeCache = Microsoft.Office.Server.Search.Query.ScopeCache.GetScopeCache(searchServiceApplication);
		if (scopeCache == null)
		{
			ULS.SendTraceTag(538719u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "KeywordQueryImsTreeBuilder::CreateGeneralScopeFilter Unable to retrieve ScopeCache");
			return null;
		}
		ScopeInformation scopeInformation = FindScopeInCache(scopeName, scopeCache, siteId);
		if (scopeInformation == null)
		{
			ULS.SendTraceTag(538720u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "KeywordQueryImsTreeBuilder::CreateGeneralScopeFilter Unable to find scope in scope cache. Scope name: {0}", scopeName);
			return null;
		}
		TreeNode treeNode = null;
		if (!string.IsNullOrWhiteSpace(scopeInformation.Filter))
		{
			treeNode = CreateScopeFilterFromQuery(scopeInformation.Filter);
		}
		if (treeNode == null)
		{
			treeNode = CreateScopeFilterFromRules(scopeCache, scopeInformation);
		}
		return treeNode;
	}

	internal TreeNode CreateScopeFilterFromQuery(string filterQuery)
	{
		FqlParser fqlParser = new FqlParser();
		try
		{
			return fqlParser.Parse(filterQuery);
		}
		catch (ParseException ex)
		{
			ULS.SendTraceTag(538721u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "KeywordQueryImsTreeBuilder::CreateScopeFilterFromQuery Parsing error for filter query: {0} Exception: {1}", filterQuery, ex.ToString());
			return null;
		}
	}

	internal TreeNode CreateScopeFilterFromRules(Microsoft.Office.Server.Search.Query.ScopeCache cache, ScopeInformation scopeInfo)
	{
		ScopeCollection allScopes = cache.ScopesManager.AllScopes;
		foreach (Scope item in allScopes)
		{
			if (item.ID == scopeInfo.ID)
			{
				Microsoft.Office.Server.Search.Query.SS14ImsLookup.ScopeFilterGenerator scopeFilterGenerator = new Microsoft.Office.Server.Search.Query.SS14ImsLookup.ScopeFilterGenerator(item.Rules);
				return scopeFilterGenerator.CreateScopeFilter();
			}
		}
		return null;
	}

	internal static ScopeInformation FindScopeInCache(string scopeName, Microsoft.Office.Server.Search.Query.ScopeCache cache, Guid siteId)
	{
		if (cache.TryGetScope(siteId, scopeName, out var scope))
		{
			return scope;
		}
		if (cache.TryGetSharedScope(scopeName, out scope))
		{
			return scope;
		}
		return null;
	}

	internal TreeNode CreateSiteFilter(string sitePath)
	{
		string token = UrlFunctions.NormalizeQuerySite(sitePath, enforceAppendix: true);
		ScopeNode scopeNode = new ScopeNode("Site");
		scopeNode.Node = new WildcardNode(token);
		return scopeNode;
	}

	private SearchServiceApplication GetSearchServiceApplication()
	{
		if (m_SearchApplicaton == null)
		{
			m_SearchApplicaton = SearchServiceApplication.GetApplication(m_searchServiceApplicationId);
		}
		return m_SearchApplicaton;
	}
}
