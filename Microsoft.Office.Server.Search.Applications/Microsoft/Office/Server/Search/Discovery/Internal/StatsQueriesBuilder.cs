using System.Collections.Generic;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql.SyntaxTree;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

internal class StatsQueriesBuilder
{
	private const string ExtraTermsAllowed = "ExtraTermsAllowed";

	private string KqlQuery;

	public StatsQueriesBuilder(string kqlQuery)
	{
		KqlQuery = kqlQuery;
	}

	private static bool isParsingNecessary(TreeNode node)
	{
		if (typeof(AndNode).IsInstanceOfType(node) || typeof(OrNode).IsInstanceOfType(node) || typeof(NearNode).IsInstanceOfType(node) || typeof(OnearNode).IsInstanceOfType(node))
		{
			return true;
		}
		return false;
	}

	private static string getOperatorKeyword(TreeNode node)
	{
		string result = null;
		if (typeof(AndNode).IsInstanceOfType(node))
		{
			result = " AND ";
		}
		else if (typeof(OrNode).IsInstanceOfType(node))
		{
			result = " OR ";
		}
		else if (typeof(NearNode).IsInstanceOfType(node))
		{
			result = $" NEAR(n={getNearDistance(node)}) ";
		}
		else if (typeof(OnearNode).IsInstanceOfType(node))
		{
			result = $" ONEAR(n={getNearDistance(node)}) ";
		}
		return result;
	}

	private static int getNearDistance(TreeNode node)
	{
		int result = 8;
		object obj = node["ExtraTermsAllowed"];
		if (obj != null)
		{
			result = (int)obj;
		}
		return result;
	}

	public List<string> GenerateStatsQueries()
	{
		List<string> list = new List<string>();
		if (string.IsNullOrEmpty(KqlQuery))
		{
			return list;
		}
		Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql.Scanner scanner = new Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql.Scanner();
		scanner.SetSource(KqlQuery, 0);
		KqlToAstParser kqlToAstParser = new KqlToAstParser();
		kqlToAstParser.scanner = scanner;
		KqlToAstParser kqlToAstParser2 = kqlToAstParser;
		if (!kqlToAstParser2.Parse())
		{
			throw new ParseException(0, "Error when parsing query: " + KqlQuery);
		}
		AstNode result = kqlToAstParser2.Result;
		KqlQuerySyntaxBuilder kqlQuerySyntaxBuilder = new KqlQuerySyntaxBuilder();
		result.Accept(kqlQuerySyntaxBuilder);
		TreeNode value = kqlQuerySyntaxBuilder.Value;
		if (value != null && value.FirstChild != null && value.FirstChild.NextSibling != null && isParsingNecessary(value))
		{
			string operatorKeyword = getOperatorKeyword(value);
			List<TreeNode> list2 = new List<TreeNode>();
			for (TreeNode treeNode = value.FirstChild; treeNode != null; treeNode = treeNode.NextSibling)
			{
				list2.Add(treeNode);
				list.Add(treeNode["SubTreeQuery"].ToString());
			}
			for (int i = 0; i < list2.Count; i++)
			{
				TreeNode treeNode2 = list2[i];
				for (int j = 0; j < list2.Count; j++)
				{
					if (i == j)
					{
						continue;
					}
					TreeNode treeNode3 = list2[j];
					if (list2.Count > 2 && i < j)
					{
						string item = string.Concat(treeNode2["SubTreeQuery"], operatorKeyword, treeNode3["SubTreeQuery"]);
						list.Add(item);
					}
					if (!isParsingNecessary(treeNode3))
					{
						continue;
					}
					string text = treeNode2["SubTreeQuery"].ToString();
					for (TreeNode treeNode4 = treeNode3.FirstChild; treeNode4 != null; treeNode4 = treeNode4.NextSibling)
					{
						if (i > j)
						{
							list.Add(treeNode4["SubTreeQuery"].ToString() + operatorKeyword + text);
						}
						else
						{
							list.Add(text + operatorKeyword + treeNode4["SubTreeQuery"].ToString());
						}
					}
				}
			}
		}
		ULS.SendTraceTag(1402842u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "GenerateStatsQueries: Total # of queries returned = {0}", list.Count);
		for (int k = 0; k < list.Count; k++)
		{
			ULS.SendTraceTag(1402843u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "StatsQueries [{0}]: {1}", k, list[k]);
		}
		return list;
	}
}
