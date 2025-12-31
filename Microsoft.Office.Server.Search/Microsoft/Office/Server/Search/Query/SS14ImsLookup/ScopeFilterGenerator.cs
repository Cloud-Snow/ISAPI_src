using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Ceres.Evaluation.Operators.Expressions.BuiltIn;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query.SS14ImsLookup;

internal class ScopeFilterGenerator
{
	private const string SitePropertyName = "Site";

	private const string SitePathPropertyName = "SitePath";

	private readonly ScopeRuleCollection rules;

	private List<TreeNode> requireList = new List<TreeNode>();

	private List<TreeNode> includeList = new List<TreeNode>();

	private List<TreeNode> excludeList = new List<TreeNode>();

	internal ScopeFilterGenerator(ScopeRuleCollection rules)
	{
		this.rules = rules;
	}

	internal TreeNode CreateScopeFilter()
	{
		ProcessRules();
		TreeNode first = BuildIncludeFilter();
		TreeNode second = BuildRequireFilter();
		TreeNode treeNode = CombineFilters(first, second);
		if (treeNode == null)
		{
			TreeNode treeNode2 = BuildExcludeFilter();
			treeNode = treeNode2;
		}
		else if (excludeList.Count > 0)
		{
			AndNotNode andNotNode = new AndNotNode();
			andNotNode.PrimaryNode = treeNode;
			foreach (TreeNode exclude in excludeList)
			{
				andNotNode.AddSecondaryNode(exclude);
			}
			treeNode = andNotNode;
		}
		return treeNode;
	}

	private TreeNode CombineFilters(TreeNode first, TreeNode second)
	{
		if (first == null)
		{
			return second;
		}
		if (second == null)
		{
			return first;
		}
		AndNode andNode = new AndNode();
		andNode.AddNode(first);
		andNode.AddNode(second);
		return andNode;
	}

	private TreeNode BuildExcludeFilter()
	{
		switch (excludeList.Count)
		{
		case 0:
			return null;
		case 1:
		{
			NotNode notNode2 = new NotNode();
			notNode2.Node = excludeList[0];
			return notNode2;
		}
		default:
		{
			AndNode andNode = new AndNode();
			{
				foreach (TreeNode include in includeList)
				{
					NotNode notNode = new NotNode();
					notNode.Node = include;
					andNode.AddNode(notNode);
				}
				return andNode;
			}
		}
		}
	}

	private TreeNode BuildIncludeFilter()
	{
		switch (includeList.Count)
		{
		case 0:
			return null;
		case 1:
			return includeList[0];
		default:
		{
			OrNode orNode = new OrNode();
			{
				foreach (TreeNode include in includeList)
				{
					orNode.AddNode(include);
				}
				return orNode;
			}
		}
		}
	}

	private TreeNode BuildRequireFilter()
	{
		switch (requireList.Count)
		{
		case 0:
			return null;
		case 1:
			return requireList[0];
		default:
		{
			AndNode andNode = new AndNode();
			{
				foreach (TreeNode require in requireList)
				{
					andNode.AddNode(require);
				}
				return andNode;
			}
		}
		}
	}

	private void ProcessRules(bool queryStringMode = false)
	{
		foreach (ScopeRule rule3 in rules)
		{
			switch (rule3.RuleType)
			{
			case ScopeRuleType.PropertyQuery:
			{
				PropertyQueryScopeRule rule2 = rule3 as PropertyQueryScopeRule;
				ProcessPropertyQueryRule(rule2);
				break;
			}
			case ScopeRuleType.Url:
			{
				UrlScopeRule rule = rule3 as UrlScopeRule;
				ProcessUrlRule(rule, queryStringMode);
				break;
			}
			}
		}
	}

	private void ProcessPropertyQueryRule(PropertyQueryScopeRule rule)
	{
		if (rule != null)
		{
			ScopeNode scopeNode = new ScopeNode(rule.Property.Name);
			TokenNode node = new TokenNode(rule.Value.ToLowerInvariant());
			scopeNode.Node = node;
			AddToFilterList(rule.FilterBehavior, scopeNode);
		}
	}

	private void ProcessUrlRule(UrlScopeRule rule, bool queryStringMode)
	{
		if (rule != null)
		{
			TreeNode treeNode = null;
			if (queryStringMode)
			{
				ScopeNode scopeNode = new ScopeNode("Site");
				scopeNode.Node = new WildcardNode(rule.MatchingString);
				treeNode = scopeNode;
			}
			else
			{
				string token = UrlFunctions.NormalizeQuerySite(rule.MatchingString, enforceAppendix: true);
				ScopeNode scopeNode2 = new ScopeNode("SitePath");
				scopeNode2.Node = new WildcardNode(token);
				treeNode = scopeNode2;
			}
			AddToFilterList(rule.FilterBehavior, treeNode);
		}
	}

	private void AddToFilterList(ScopeRuleFilterBehavior behavior, TreeNode node)
	{
		switch (behavior)
		{
		case ScopeRuleFilterBehavior.Include:
			includeList.Add(node);
			break;
		case ScopeRuleFilterBehavior.Require:
			requireList.Add(node);
			break;
		case ScopeRuleFilterBehavior.Exclude:
			excludeList.Add(node);
			break;
		}
	}

	private string GetQueryFromScopeRuleTreeNode(TreeNode node)
	{
		if (node.GetType() != typeof(ScopeNode))
		{
			throw new ArgumentException();
		}
		ScopeNode scopeNode = (ScopeNode)node;
		string scope = scopeNode.Scope;
		string text = ((!(scope == "Site")) ? ((TokenNode)scopeNode.Node).Token : ((WildcardNode)scopeNode.Node).Token);
		string text2 = text.Replace("\"", "\"\"");
		string text3 = ((text.IndexOf(' ') == -1) ? text2 : ("\"" + text2 + "\""));
		return scope + ":" + text3;
	}

	internal string GetScopeQuery()
	{
		ProcessRules(queryStringMode: true);
		string first = BuildIncludeQuery();
		string second = BuildRequireQuery();
		string text = CombineQueries(first, second);
		if (text == null)
		{
			string text2 = BuildExcludeQuery();
			text = text2;
		}
		else if (excludeList.Count > 0)
		{
			text = "(" + text + ")";
			foreach (TreeNode exclude in excludeList)
			{
				text = text + " AND NOT " + GetQueryFromScopeRuleTreeNode(exclude);
			}
		}
		return text;
	}

	private string CombineQueries(string first, string second)
	{
		if (first == null)
		{
			return second;
		}
		if (second == null)
		{
			return first;
		}
		return "( " + first + " ) AND ( " + second + " )";
	}

	private string BuildExcludeQuery()
	{
		switch (excludeList.Count)
		{
		case 0:
			return null;
		case 1:
			return "NOT " + GetQueryFromScopeRuleTreeNode(excludeList[0]);
		default:
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (TreeNode include in includeList)
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(" AND ");
				}
				stringBuilder.Append("NOT ");
				stringBuilder.Append(GetQueryFromScopeRuleTreeNode(include));
			}
			return stringBuilder.ToString();
		}
		}
	}

	private string BuildIncludeQuery()
	{
		if (includeList.Count == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (TreeNode include in includeList)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(" OR ");
			}
			stringBuilder.Append(GetQueryFromScopeRuleTreeNode(include));
		}
		return stringBuilder.ToString();
	}

	private string BuildRequireQuery()
	{
		if (requireList.Count == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (TreeNode require in requireList)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(" AND ");
			}
			stringBuilder.Append(GetQueryFromScopeRuleTreeNode(require));
		}
		return stringBuilder.ToString();
	}
}
