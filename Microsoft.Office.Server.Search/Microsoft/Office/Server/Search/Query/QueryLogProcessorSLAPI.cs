using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing;
using Microsoft.Ceres.InteractionEngine.Processing.BuiltIn.Parsing.Kql;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal class QueryLogProcessorSLAPI
{
	private const string OOBCBSClientTypePropertyName = "OOBCBSClientType";

	internal static void RecordPageImpressionSLAPI(QueryProperties properties, QueryLogPageImpression pageInfo, PageImpressionInfo info, ResultTableCollection results)
	{
		if (properties == null)
		{
			ULS.SendTraceTag(3954368u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SLAPI::QueryResultImpression: query properties are not passed. Skip logging page impression.");
			return;
		}
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			string value = Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineConstants.PropertiesContractVersionDefault.ToString();
			if (properties.TryGetValue("PropertiesContractVersion", out var value2))
			{
				value = (string)value2;
			}
			Guid result = Guid.Empty;
			if (properties.TryGetValue("QuerySession", out var value3) && value3 != null && !Guid.TryParse(value3.ToString(), out result))
			{
				result = Guid.Empty;
			}
			bool result2 = false;
			if (properties.TryGetValue("SuggestedQuery", out var value4) && value4 != null && !bool.TryParse(value4.ToString(), out result2))
			{
				result2 = false;
			}
			bool result3 = false;
			if (properties.TryGetValue("AdvancedSearch", out var value5) && value5 != null && !bool.TryParse(value5.ToString(), out result3))
			{
				result3 = false;
			}
			KeywordQueryProperties keywordQueryProperties = properties as KeywordQueryProperties;
			string value6 = string.Empty;
			if (keywordQueryProperties != null && keywordQueryProperties.RefinementFilters != null && keywordQueryProperties.RefinementFilters.Count > 0)
			{
				string[] array = new string[keywordQueryProperties.RefinementFilters.Count];
				keywordQueryProperties.RefinementFilters.CopyTo(array, 0);
				value6 = string.Join(";", array);
			}
			int num = 0;
			KqlParser kqlParser = new KqlParser();
			string value7 = string.Empty;
			ParsingContext parsingContext = new ParsingContext();
			parsingContext.CultureInfo = properties.Culture;
			parsingContext.TimeZoneConverter = null;
			parsingContext.ImplicitAndBehavior = properties.KeywordInclusion == KeywordInclusion.AllKeywords;
			parsingContext.PropertyLookup = null;
			parsingContext.SpecialPropertyHandler = null;
			ParsingContext context = parsingContext;
			if (!string.IsNullOrEmpty(properties.QueryText))
			{
				string searchTerms;
				try
				{
					kqlParser.Parse(properties.QueryText, context, out searchTerms);
				}
				catch (ParseException)
				{
					searchTerms = properties.QueryText;
					ULS.SendTraceTag(4339935u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SLAPI::QueryResultImpression--unable to parse query text with KQL");
				}
				if (!string.IsNullOrEmpty(searchTerms.Trim()))
				{
					string[] source = searchTerms.Split(new char[2] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
					num = source.Count();
					value7 = source.Aggregate(new StringBuilder(), (StringBuilder stringBuilder, string term) => stringBuilder.Append(" ").Append(GenerateHashTerm(term))).ToString().Trim();
				}
			}
			string value8 = string.Empty;
			string value9 = string.Empty;
			int num2 = 0;
			if (results != null)
			{
				value8 = results.SpellingSuggestion;
				value9 = results.QueryId;
				num2 = ((results.TriggeredRules != null) ? results.TriggeredRules.Count : 0);
			}
			string text = info.PageImpressionId.ToString(CultureInfo.InvariantCulture);
			dictionary.Add("BasePageImpressionId", pageInfo.BasePageImpressionId.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("ClientType", properties.ContainsKey("OOBCBSClientType") ? properties["OOBCBSClientType"] : properties.ClientType);
			dictionary.Add("DidYouMean", value8);
			dictionary.Add("IsAdvancedSearch", result3);
			dictionary.Add("PageImpressionId", text);
			dictionary.Add("ProductVersion", string.Format(CultureInfo.InvariantCulture, "{0}.{1}.{2}.{3}", SPFarm.Local.BuildVersion.Major, SPFarm.Local.BuildVersion.Minor, SPFarm.Local.BuildVersion.Build, SPFarm.Local.BuildVersion.Revision));
			dictionary.Add("Query", Microsoft.Office.Server.Search.Query.QueryLogProcessor.NormalizeQueryString(properties.QueryText));
			dictionary.Add("QueryHash", value7);
			dictionary.Add("QueryId", value9);
			dictionary.Add("QueryLocale", (properties.Culture == null) ? 1033 : properties.Culture.LCID);
			dictionary.Add("QuerySuggested", result2);
			dictionary.Add("RankingModelId", properties.RankingModelId);
			dictionary.Add("Refiners", value6);
			dictionary.Add("SearchTime", pageInfo.SearchTime);
			dictionary.Add("SessionId", result);
			dictionary.Add("SiteId", properties.SiteId);
			dictionary.Add("SourceId", properties.SourceId);
			dictionary.Add("TriggeredRulesCount", num2);
			dictionary.Add("UIVersion", value);
			dictionary.Add("WebId", properties.WebId);
			dictionary.Add("WebTemplate", properties.WebTemplate);
			dictionary.Add("WordsCount", num);
			SPSimpleUsageEventLog.WriteLog("QueryResultImpression", dictionary);
			foreach (QueryLogPageImpressionBlock block in pageInfo.Blocks)
			{
				RecordPageImpressionBlockSLAPI(text, block);
			}
			foreach (QueryLogPageImpressionResult result4 in pageInfo.Results)
			{
				RecordPageImpressionResultSLAPI(text, result4);
			}
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(3954369u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SLAPI::QueryResultImpression--Exception: {0}", ex4.ToString());
		}
	}

	private static string GenerateHashTerm(string term)
	{
		using SHA256 sHA = SHA256.Create();
		byte[] array = sHA.ComputeHash(Encoding.UTF8.GetBytes(term.ToUpperInvariant()));
		return BitConverter.ToString(array).Replace("-", "");
	}

	internal static void RecordPageImpressionBlockSLAPI(string pageImpressionId, QueryLogPageImpressionBlock piBlock)
	{
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("BlockId", piBlock.BlockId);
			dictionary.Add("BlockIndex", piBlock.BlockPosition);
			dictionary.Add("BlockType", (int)piBlock.BlockType);
			dictionary.Add("PageImpressionId", pageImpressionId);
			dictionary.Add("QueryConditionRuleType", (int)piBlock.QueryConditionRuleType);
			dictionary.Add("TotalResultCount", piBlock.TotalResultsCount.ToString(CultureInfo.InvariantCulture));
			SPSimpleUsageEventLog.WriteLog("QueryResultImpressionBlock", dictionary);
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(3954370u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SLAPI::RecordPageImpressionBlockSLAPI--Exception: {0}", ex3.ToString());
		}
	}

	internal static void RecordPageImpressionResultSLAPI(string pageImpressionId, QueryLogPageImpressionResult piResult)
	{
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("BlockType", (int)piResult.BlockType);
			dictionary.Add("PageImpressionId", pageImpressionId);
			dictionary.Add("ResultPosition", piResult.ResultPosition);
			dictionary.Add("Url", (piResult.Url == null) ? string.Empty : piResult.Url.ToUpperInvariant());
			SPSimpleUsageEventLog.WriteLog("QueryResultImpressionResult", dictionary);
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(3954371u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SLAPI::RecordPageImpressionResultSLAPI--Exception: {0}", ex3.ToString());
		}
	}

	internal static void RecordPageClickSLAPI(QueryLogPageClick click)
	{
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("BlockType", (int)click.BlockType);
			dictionary.Add("ClickTime", click.ClickTime.ToUniversalTime());
			dictionary.Add("ClickType", (int)click.ClickType);
			dictionary.Add("PageImpressionId", click.PageImpressionId.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("ResultPosition", click.ResultPosition);
			dictionary.Add("SubResultIndex", (int)click.SubResultIndex);
			dictionary.Add("TenantId", click.TenantId);
			SPSimpleUsageEventLog.WriteLog("QueryResultPageClick", dictionary);
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(3954372u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SLAPI::RecordPageClickSLAPI--Exception: {0}", ex3.ToString());
		}
	}
}
