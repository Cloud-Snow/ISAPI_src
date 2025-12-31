using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Configuration;
using System.Web.Script.Services;
using System.Web.Services;
using System.Web.Services.Protocols;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Search.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Search.Query;

[Obsolete("This class is obsolete.")]
[ScriptService]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebService(Namespace = "http://microsoft.com/webservices/SharePoint/QueryService", Description = "Microsoft SharePoint Foundation 2016  Search Query Web Service")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public sealed class QueryService : WebService
{
	private class NoResultsException : Exception
	{
	}

	private class MissingQueryException : Exception
	{
	}

	private sealed class StringWriterUTF8 : StringWriter
	{
		public override Encoding Encoding => Encoding.UTF8;

		public StringWriterUTF8(IFormatProvider formatProvider)
			: base(formatProvider)
		{
		}
	}

	private struct SortProp
	{
		internal readonly string property;

		internal readonly SortDirection sortdirection;

		internal SortProp(string prop, SortDirection sortDirection)
		{
			property = prop;
			sortdirection = sortDirection;
		}
	}

	private enum QueryMethod
	{
		QueryEx,
		Query,
		QuerySuggestions
	}

	private const string STR_REG_PROVIDER_NAME_CONST = "Microsoft SharePoint Foundation 2016  Search";

	private const string STR_REG_QUERY_PATH_CONST = "/_vti_bin/spsearch.asmx";

	private const string STR_RESPONSE_TXT_COPYRIGHT = "Microsoft® SharePoint® Foundation 2016  Search";

	private const string STR_REG_CONFIG_NAMESPACE = "urn:Microsoft.MSSearch.Response.Config";

	private const string STR_REG_RESULTS_NAMESPACE = "urn:Microsoft.Search.Registration.Response";

	private const string STR_RESPONSE_NAMESPACE = "urn:Microsoft.Search.Response";

	private const string STR_RESPONSE_DOCUMENT_NAMESPACE = "urn:Microsoft.Search.Response.Document";

	private const string STR_RESPONSE_QUERYSUGGESTION_NAMESPACE = "urn:Microsoft.Search.Response.QuerySuggestion";

	private const string STR_RESPONSE_PROPERTIES_NAMESPACE = "urn:Microsoft.Search.Response.Document.Document";

	private const string STR_REG_SERVICE_CATEGORY_CONST = "INTRANET_GENERAL";

	private const string STR_REG_SERVICE_DESCRIPTION_CONST = "This service allows you to search the site : ";

	private const string RESULTPROVIDER_FASTSEARCH = "FASTSEARCH";

	private const string RESULTPROVIDER_SHAREPOINTSEARCH = "SHAREPOINTSEARCH";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_BOOLEAN = "Boolean";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_STRING = "String";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_DATETIME = "DateTime";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_DECIMAL = "Decimal";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_DOUBLE = "Double";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_SINGLE = "Single";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_INT32 = "Int32";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_INT64 = "Int64";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_UINT32 = "UInt32";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_UINT64 = "UInt64";

	public const string STR_BPG_DOCUMENT_PROPERTY_TYPE_OBJECT = "Object";

	private const int maxUnrecognizedNodes = 25;

	private static string SoapNamespace = "http://microsoft.com/webservices/SharePoint/QueryService";

	private void EnsureQueryServiceRights()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null || !contextWeb.DoesUserHavePermissions(SPBasePermissions.ViewPages))
		{
			ULS.SendTraceTag(1684944503u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Access denied calling QueryWebService for user {0}.", WindowsIdentity.GetCurrent().Name);
			throw new UnauthorizedAccessException();
		}
	}

	private static void ThrowIfSeen(Dictionary<string, bool> tblSeenElements, XmlTextReader reader)
	{
		if (tblSeenElements.ContainsKey(reader.LocalName))
		{
			throw new XmlException(StringResourceManager.GetString(LocStringId.SearchAsmx_DuplicateSearchXml_Exception), null, reader.LineNumber, reader.LinePosition);
		}
		tblSeenElements.Add(reader.LocalName, value: true);
	}

	private static void ThrowIfTooComplex(ref int count, XmlTextReader reader)
	{
		if (count > 25)
		{
			throw new XmlException(StringResourceManager.GetString(LocStringId.SearchAsmx_SearchXmlTooComplex_Exception), null, reader.LineNumber, reader.LinePosition);
		}
		count++;
	}

	private ResultTableCollection DoQuery(QueryMethod queryMethod, string queryXml, ref string domain, ref string queryId, ref int startAt, ref bool fStandardResults, ref object querySuggestions)
	{
		if (string.IsNullOrEmpty(queryXml))
		{
			throw new ArgumentNullException("queryXml");
		}
		string text = null;
		string text2 = null;
		string text3 = null;
		int num = 10;
		string rankingModelId = null;
		bool enableStemming = false;
		bool trimDuplicates = true;
		bool ignoreAllNoiseQuery = true;
		bool flag = true;
		bool flag2 = true;
		Dictionary<string, bool> tblSeenElements = new Dictionary<string, bool>();
		int count = 0;
		StringCollection stringCollection = new StringCollection();
		StringCollection stringCollection2 = new StringCollection();
		List<SortProp> list = new List<SortProp>();
		XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(queryXml));
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmlTextReader.ReadStartElement("QueryPacket");
		xmlTextReader.MoveToContent();
		while (xmlTextReader.NodeType != XmlNodeType.EndElement)
		{
			if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Query")
			{
				ThrowIfSeen(tblSeenElements, xmlTextReader);
				domain = xmlTextReader.GetAttribute("domain");
				if (!xmlTextReader.IsEmptyElement)
				{
					xmlTextReader.Read();
					while (xmlTextReader.NodeType != XmlNodeType.EndElement)
					{
						if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "QueryId")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							queryId = xmlTextReader.ReadElementString();
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Context")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							if (!xmlTextReader.IsEmptyElement)
							{
								xmlTextReader.Read();
								while (xmlTextReader.NodeType != XmlNodeType.EndElement)
								{
									if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "QueryText")
									{
										ThrowIfSeen(tblSeenElements, xmlTextReader);
										text = xmlTextReader.GetAttribute("language");
										text2 = xmlTextReader.GetAttribute("type");
										text3 = xmlTextReader.ReadElementString();
									}
									else
									{
										ThrowIfTooComplex(ref count, xmlTextReader);
										xmlTextReader.Skip();
									}
									xmlTextReader.MoveToContent();
								}
								xmlTextReader.ReadEndElement();
							}
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Range")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							if (!xmlTextReader.IsEmptyElement)
							{
								xmlTextReader.Read();
								while (xmlTextReader.NodeType != XmlNodeType.EndElement)
								{
									if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "StartAt")
									{
										ThrowIfSeen(tblSeenElements, xmlTextReader);
										startAt = xmlTextReader.ReadElementContentAsInt();
									}
									else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Count")
									{
										ThrowIfSeen(tblSeenElements, xmlTextReader);
										num = xmlTextReader.ReadElementContentAsInt();
									}
									else
									{
										ThrowIfTooComplex(ref count, xmlTextReader);
										xmlTextReader.Skip();
									}
									xmlTextReader.MoveToContent();
								}
								xmlTextReader.ReadEndElement();
							}
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Properties")
						{
							fStandardResults = false;
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							if (!xmlTextReader.IsEmptyElement)
							{
								xmlTextReader.Read();
								while (xmlTextReader.NodeType != XmlNodeType.EndElement)
								{
									if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Property")
									{
										string attribute = xmlTextReader.GetAttribute("name");
										if (!string.IsNullOrEmpty(attribute))
										{
											stringCollection.Add(attribute);
											string attribute2 = xmlTextReader.GetAttribute("HitHighLight");
											if (!string.IsNullOrEmpty(attribute2))
											{
												bool result = false;
												if (bool.TryParse(attribute2, out result) && result)
												{
													stringCollection2.Add(attribute);
												}
											}
										}
										xmlTextReader.Skip();
									}
									else if (xmlTextReader.NodeType != XmlNodeType.Whitespace)
									{
										throw new XmlException(StringResourceManager.GetString(LocStringId.SearchAsmx_SearchXmlBadNode_Exception), null, xmlTextReader.LineNumber, xmlTextReader.LinePosition);
									}
									xmlTextReader.MoveToContent();
								}
								xmlTextReader.ReadEndElement();
							}
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "SortByProperties")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							if (!xmlTextReader.IsEmptyElement)
							{
								xmlTextReader.Read();
								while (xmlTextReader.NodeType != XmlNodeType.EndElement)
								{
									if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "SortByProperty")
									{
										SortDirection sortDirection = SortDirection.Descending;
										if (xmlTextReader.GetAttribute("direction") == "Ascending")
										{
											sortDirection = SortDirection.Ascending;
										}
										list.Add(new SortProp(xmlTextReader.GetAttribute("name"), sortDirection));
										xmlTextReader.Skip();
									}
									else if (xmlTextReader.NodeType != XmlNodeType.Whitespace)
									{
										throw new XmlException(StringResourceManager.GetString(LocStringId.SearchAsmx_SearchXmlBadNode_Exception), null, xmlTextReader.LineNumber, xmlTextReader.LinePosition);
									}
									xmlTextReader.MoveToContent();
								}
								xmlTextReader.ReadEndElement();
							}
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "RelevanceModel")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							rankingModelId = xmlTextReader.ReadElementContentAsString();
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "EnableStemming")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							enableStemming = xmlTextReader.ReadElementContentAsBoolean();
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "TrimDuplicates")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							trimDuplicates = xmlTextReader.ReadElementContentAsBoolean();
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "IgnoreAllNoiseQuery")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							ignoreAllNoiseQuery = xmlTextReader.ReadElementContentAsBoolean();
						}
						else if (xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "ImplicitAndBehavior")
						{
							ThrowIfSeen(tblSeenElements, xmlTextReader);
							flag = xmlTextReader.ReadElementContentAsBoolean();
						}
						else
						{
							ThrowIfTooComplex(ref count, xmlTextReader);
							xmlTextReader.Skip();
						}
						xmlTextReader.MoveToContent();
					}
					xmlTextReader.ReadEndElement();
				}
			}
			else
			{
				ThrowIfTooComplex(ref count, xmlTextReader);
				xmlTextReader.Skip();
			}
			xmlTextReader.MoveToContent();
		}
		xmlTextReader.ReadEndElement();
		if (text3 == null)
		{
			throw new MissingQueryException();
		}
		SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
		_ = contextSite.RootWeb.Title;
		int timeout = 10000;
		int totalRowsExactMinimum = startAt + 2 * num;
		int summaryLength = 200;
		CultureInfo culture = ((text == null) ? CultureInfo.CurrentCulture : new CultureInfo(text));
		Query query = null;
		try
		{
			if (contextSite.SearchServiceInstance == null)
			{
				throw new SearchServiceNotFoundException();
			}
			SPSearchServiceInstance sPSearchServiceInstance = contextSite.SearchServiceInstance as SPSearchServiceInstance;
			if (sPSearchServiceInstance == null)
			{
				throw new SearchServiceNotFoundException();
			}
			_ = sPSearchServiceInstance.ApplicationName;
			if (text2 != null && text2 == "MSSQLFT")
			{
				query = new FullTextSqlQuery(contextSite);
				fStandardResults = false;
			}
			else
			{
				KeywordQuery keywordQuery = new KeywordQuery(contextSite);
				StringEnumerator enumerator = stringCollection.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						keywordQuery.SelectProperties.Add(current);
					}
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
				foreach (SortProp item in list)
				{
					keywordQuery.SortList.Add(item.property, item.sortdirection);
				}
				StringEnumerator enumerator3 = stringCollection2.GetEnumerator();
				try
				{
					while (enumerator3.MoveNext())
					{
						string current3 = enumerator3.Current;
						keywordQuery.HitHighlightedProperties.Add(current3);
					}
				}
				finally
				{
					if (enumerator3 is IDisposable disposable2)
					{
						disposable2.Dispose();
					}
				}
				keywordQuery.TimeZone = SearchCommon.GetCurrentTimeZone();
				query = keywordQuery;
			}
			query.RowLimit = num;
			query.StartRow = startAt - 1;
			query.QueryText = text3;
			query.TrimDuplicates = trimDuplicates;
			query.RankingModelId = rankingModelId;
			query.EnableStemming = enableStemming;
			query.IgnoreAllNoiseQuery = ignoreAllNoiseQuery;
			query.KeywordInclusion = ((!flag) ? KeywordInclusion.AnyKeyword : KeywordInclusion.AllKeywords);
			query.Timeout = timeout;
			query.TotalRowsExactMinimum = totalRowsExactMinimum;
			query.SummaryLength = summaryLength;
			query.MaxSnippetLength = ((query.SummaryLength > 200) ? (query.SummaryLength / 3) : query.SummaryLength);
			query.DesiredSnippetLength = ((query.SummaryLength > 200) ? (query.SummaryLength / 4) : (query.SummaryLength / 2));
			query.SiteContext = new Uri(contextSite.Url);
			query.Culture = culture;
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(" site:\"");
			stringBuilder.Append(contextSite.Url);
			stringBuilder.Append('"');
			query.QueryText += stringBuilder.ToString();
			switch (queryMethod)
			{
			case QueryMethod.Query:
				query.ResultTypes = ResultType.RelevantResults;
				break;
			case QueryMethod.QueryEx:
				if (flag2)
				{
					query.ResultTypes |= ResultType.RelevantResults;
				}
				break;
			}
			query.AuthenticationType = QueryAuthenticationType.NtAuthenticatedQuery;
			if (SPSecurity.AuthenticationMode != AuthenticationMode.Windows)
			{
				query.AuthenticationType = QueryAuthenticationType.PluggableAuthenticatedQuery;
			}
			return query.Execute();
		}
		finally
		{
			query?.Dispose();
		}
	}

	public QueryService()
	{
		EnsureQueryServiceRights();
	}

	[SoapDocumentMethod(Action = "urn:Microsoft.Search/Query", RequestNamespace = "urn:Microsoft.Search", ResponseNamespace = "urn:Microsoft.Search")]
	[WebMethod]
	public string Query(string queryXml)
	{
		if (string.IsNullOrEmpty(queryXml))
		{
			throw new ArgumentNullException("queryXml");
		}
		string domain = null;
		string queryId = null;
		int startAt = 1;
		bool fStandardResults = true;
		object querySuggestions = null;
		try
		{
			ResultTableCollection resultTableCollection = DoQuery(QueryMethod.Query, queryXml, ref domain, ref queryId, ref startAt, ref fStandardResults, ref querySuggestions);
			ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
			if (resultTable.RowCount == 0)
			{
				throw new NoResultsException();
			}
			StringWriter stringWriter = new StringWriterUTF8(CultureInfo.InvariantCulture);
			XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("ResponsePacket", "urn:Microsoft.Search.Response");
			xmlTextWriter.WriteStartElement("Response");
			if (domain != null)
			{
				xmlTextWriter.WriteAttributeString("domain", domain);
			}
			if (queryId != null)
			{
				xmlTextWriter.WriteElementString("QueryId", queryId);
			}
			xmlTextWriter.WriteStartElement("Range");
			xmlTextWriter.WriteStartElement("StartAt");
			xmlTextWriter.WriteValue(startAt);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Count");
			xmlTextWriter.WriteValue(resultTable.RowCount);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("TotalAvailable");
			xmlTextWriter.WriteValue(resultTable.TotalRows);
			xmlTextWriter.WriteEndElement();
			int num = -1;
			int num2 = -1;
			int num3 = -1;
			int num4 = -1;
			int num5 = -1;
			int num6 = -1;
			for (int i = 0; i < resultTable.FieldCount; i++)
			{
				string name = resultTable.GetName(i);
				switch (name.ToLower())
				{
				case "title":
					num = i;
					break;
				case "dav:href":
				case "path":
					num2 = i;
					break;
				case "description":
					num3 = i;
					break;
				case "write":
					num4 = i;
					break;
				case "rank":
					num5 = i;
					break;
				case "size":
					num6 = i;
					break;
				}
			}
			if (num2 == -1)
			{
				throw new QueryWebServiceMissingProps(StringResourceManager.GetString(LocStringId.SearchResults_QueryWebServiceMissingPropsExceptionMsg_Error));
			}
			if (num == -1 || num2 == -1 || num3 == -1 || num4 == -1 || num5 == -1 || num6 == -1)
			{
				fStandardResults = false;
			}
			xmlTextWriter.WriteStartElement("Results");
			while (resultTable.Read())
			{
				xmlTextWriter.WriteStartElement("Document", "urn:Microsoft.Search.Response.Document");
				if (fStandardResults)
				{
					xmlTextWriter.WriteStartAttribute("relevance");
					xmlTextWriter.WriteValue(GetDoubleValue(resultTable, num5));
					xmlTextWriter.WriteEndAttribute();
					xmlTextWriter.WriteElementString("Title", resultTable.GetString(num));
					xmlTextWriter.WriteStartElement("Action");
					xmlTextWriter.WriteStartElement("LinkUrl");
					xmlTextWriter.WriteStartAttribute("size");
					xmlTextWriter.WriteValue(GetInt64Value(resultTable, num6));
					xmlTextWriter.WriteEndAttribute();
					string text = resultTable.GetString(num2);
					string fileExtension = GetFileExtension(text);
					if (fileExtension != null)
					{
						xmlTextWriter.WriteAttributeString("fileExt", fileExtension);
					}
					xmlTextWriter.WriteString(text);
					xmlTextWriter.WriteEndElement();
					xmlTextWriter.WriteEndElement();
					xmlTextWriter.WriteElementString("Description", resultTable.GetString(num3));
					xmlTextWriter.WriteStartElement("Date");
					xmlTextWriter.WriteValue(GetDateTimeValue(resultTable, num4));
					xmlTextWriter.WriteEndElement();
				}
				else
				{
					xmlTextWriter.WriteStartElement("Action");
					xmlTextWriter.WriteStartElement("LinkUrl");
					string text2 = resultTable.GetString(num2);
					string fileExtension2 = GetFileExtension(text2);
					if (fileExtension2 != null)
					{
						xmlTextWriter.WriteAttributeString("fileExt", fileExtension2);
					}
					xmlTextWriter.WriteString(text2);
					xmlTextWriter.WriteEndElement();
					xmlTextWriter.WriteEndElement();
					xmlTextWriter.WriteStartElement("Properties", "urn:Microsoft.Search.Response.Document.Document");
					for (int j = 0; j < resultTable.FieldCount; j++)
					{
						object obj = resultTable[j];
						if (obj != null)
						{
							xmlTextWriter.WriteStartElement("Property");
							xmlTextWriter.WriteElementString("Name", resultTable.GetName(j));
							xmlTextWriter.WriteElementString("Type", MapColumnType(Type.GetTypeCode(resultTable.GetFieldType(j))));
							xmlTextWriter.WriteStartElement("Value");
							if (resultTable.Table.Columns[j].DataType == typeof(Guid))
							{
								xmlTextWriter.WriteValue(((Guid)obj/*cast due to .constrained prefix*/).ToString());
							}
							else
							{
								xmlTextWriter.WriteValue(obj);
							}
							xmlTextWriter.WriteEndElement();
							xmlTextWriter.WriteEndElement();
						}
					}
					xmlTextWriter.WriteEndElement();
				}
				xmlTextWriter.WriteEndElement();
			}
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteElementString("Status", "SUCCESS");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.Flush();
			return stringWriter.ToString();
		}
		catch (Exception ex)
		{
			if (!(ex is NoResultsException))
			{
				ULS.SendTraceTag(1684944504u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Exception caught in QueryService.Query method.  Exception message: {0}.  Stack: {1}.", ex.Message, ex.StackTrace);
			}
			ExtractErrorAndMessage(ex, out var error, out var message);
			StringWriter stringWriter2 = new StringWriterUTF8(CultureInfo.InvariantCulture);
			XmlTextWriter xmlTextWriter2 = new XmlTextWriter(stringWriter2);
			xmlTextWriter2.WriteStartDocument();
			xmlTextWriter2.WriteStartElement("ResponsePacket", "urn:Microsoft.Search.Response");
			xmlTextWriter2.WriteStartElement("Response");
			xmlTextWriter2.WriteAttributeString("domain", domain);
			if (queryId != null)
			{
				xmlTextWriter2.WriteElementString("QueryId", queryId);
			}
			xmlTextWriter2.WriteElementString("Status", error);
			xmlTextWriter2.WriteElementString("DebugErrorMessage", message);
			xmlTextWriter2.WriteEndElement();
			xmlTextWriter2.WriteEndElement();
			xmlTextWriter2.Flush();
			return stringWriter2.ToString();
		}
	}

	private static DateTime GetDateTimeValue(ResultTable result, int index)
	{
		if (result.GetFieldType(index) == typeof(DateTime))
		{
			return result.GetDateTime(index);
		}
		string text = result.GetString(index);
		if (text.Contains("."))
		{
			text = text.Substring(0, text.LastIndexOf('.')) + "Z";
		}
		return DateTime.ParseExact(text, "yyyy'-'MM'-'dd'T'HH':'mm':'ss'Z'", CultureInfo.InvariantCulture);
	}

	private static long GetInt64Value(ResultTable result, int index)
	{
		if (result.GetFieldType(index) == typeof(long))
		{
			return result.GetInt64(index);
		}
		return long.Parse(result.GetString(index), CultureInfo.InvariantCulture);
	}

	private static double GetDoubleValue(ResultTable result, int index)
	{
		if (result.GetFieldType(index) == typeof(double))
		{
			return result.GetDouble(index);
		}
		if (result.GetFieldType(index) == typeof(decimal))
		{
			return (double)result.GetDecimal(index);
		}
		if (result.GetFieldType(index) == typeof(long))
		{
			return result.GetInt64(index);
		}
		return double.Parse(result.GetString(index), CultureInfo.InvariantCulture);
	}

	[WebMethod]
	public DataSet QueryEx(string queryXml)
	{
		if (string.IsNullOrEmpty(queryXml))
		{
			throw new ArgumentNullException("queryXml");
		}
		string domain = null;
		string queryId = null;
		int startAt = 1;
		bool fStandardResults = true;
		object querySuggestions = null;
		try
		{
			ResultTableCollection resultTableCollection = DoQuery(QueryMethod.QueryEx, queryXml, ref domain, ref queryId, ref startAt, ref fStandardResults, ref querySuggestions);
			DataSet dataSet = new DataSet("Results");
			if (resultTableCollection.Exists(ResultType.RelevantResults))
			{
				ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
				DataTable dataTable = new DataTable(resultTable.ResultType.ToString());
				dataTable.Load(resultTable);
				dataTable.ExtendedProperties.Add("TotalRows", resultTable.TotalRows);
				dataTable.ExtendedProperties.Add("IsTotalRowsExact", resultTable.IsTotalRowsExact);
				dataSet.Merge(dataTable);
			}
			foreach (ResultTable item in resultTableCollection)
			{
				if (item.ResultType != ResultType.RelevantResults)
				{
					DataTable dataTable2 = new DataTable(item.ResultType.ToString());
					dataTable2.Load(item);
					dataTable2.ExtendedProperties.Add("TotalRows", item.TotalRows);
					dataTable2.ExtendedProperties.Add("IsTotalRowsExact", item.IsTotalRowsExact);
					dataSet.Merge(dataTable2);
				}
			}
			StringBuilder stringBuilder = new StringBuilder();
			if (resultTableCollection.IgnoredNoiseWords != null)
			{
				string[] ignoredNoiseWords = resultTableCollection.IgnoredNoiseWords;
				foreach (string value in ignoredNoiseWords)
				{
					stringBuilder.Append(value);
					stringBuilder.Append(';');
				}
			}
			dataSet.ExtendedProperties.Add("IgnoredNoiseWords", stringBuilder.ToString());
			StringBuilder stringBuilder2 = new StringBuilder();
			if (resultTableCollection.QueryTerms != null)
			{
				string[] queryTerms = resultTableCollection.QueryTerms;
				foreach (string value2 in queryTerms)
				{
					stringBuilder2.Append(value2);
					stringBuilder2.Append(';');
				}
			}
			dataSet.ExtendedProperties.Add("QueryTerms", stringBuilder2.ToString());
			dataSet.ExtendedProperties.Add("SpellingSuggestion", resultTableCollection.SpellingSuggestion);
			dataSet.ExtendedProperties.Add("ElapsedTime", resultTableCollection.ElapsedTime);
			dataSet.ExtendedProperties.Add("Keyword", resultTableCollection.KeywordInformation.Keyword);
			dataSet.ExtendedProperties.Add("Definition", resultTableCollection.KeywordInformation.Definition);
			return dataSet;
		}
		catch (Exception ex)
		{
			ThrowSoapException(ex);
		}
		return null;
	}

	[SoapDocumentMethod(Action = "urn:Microsoft.Search/Registration", RequestNamespace = "urn:Microsoft.Search", ResponseNamespace = "urn:Microsoft.Search")]
	[WebMethod]
	public string Registration(string registrationXml)
	{
		if (string.IsNullOrEmpty(registrationXml))
		{
			throw new ArgumentNullException("registrationXml");
		}
		try
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			string text = "{" + contextSite.ID.ToString() + "}";
			XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(registrationXml));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlTextReader.ReadStartElement("RegistrationRequest");
			StringWriter stringWriter = new StringWriterUTF8(CultureInfo.InvariantCulture);
			XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("ProviderUpdate", "urn:Microsoft.Search.Registration.Response");
			xmlTextWriter.WriteStartElement("Status");
			xmlTextWriter.WriteString("SUCCESS");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Providers");
			xmlTextWriter.WriteStartElement("Provider");
			xmlTextWriter.WriteStartElement("Id");
			xmlTextWriter.WriteString(text);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Name");
			xmlTextWriter.WriteString("Microsoft SharePoint Foundation 2016  Search");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("QueryPath");
			xmlTextWriter.WriteString(contextSite.Url + "/_vti_bin/spsearch.asmx");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Type");
			xmlTextWriter.WriteString("SOAP");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Services");
			xmlTextWriter.WriteStartElement("Service");
			xmlTextWriter.WriteStartElement("Id");
			xmlTextWriter.WriteString(text);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Name");
			xmlTextWriter.WriteString(contextSite.RootWeb.Title);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Category");
			xmlTextWriter.WriteString("INTRANET_GENERAL");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Description");
			xmlTextWriter.WriteString("This service allows you to search the site : " + contextSite.RootWeb.Title);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Copyright");
			xmlTextWriter.WriteString("Microsoft® SharePoint® Foundation 2016  Search");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteStartElement("Display");
			xmlTextWriter.WriteString("On");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.Flush();
			return stringWriter.ToString();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684944505u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Exception caught in QueryService.Registration method.  Exception message: {0}.  Stack: {1}.", ex.Message, ex.StackTrace);
			ExtractErrorAndMessage(ex, out var error, out var message);
			StringWriter stringWriter2 = new StringWriterUTF8(CultureInfo.InvariantCulture);
			XmlTextWriter xmlTextWriter2 = new XmlTextWriter(stringWriter2);
			xmlTextWriter2.WriteStartDocument();
			xmlTextWriter2.WriteStartElement("ProviderUpdate", "urn:Microsoft.Search.Registration.Response");
			xmlTextWriter2.WriteElementString("Status", error);
			xmlTextWriter2.WriteElementString("DebugErrorMessage", message);
			xmlTextWriter2.WriteEndElement();
			xmlTextWriter2.Flush();
			return stringWriter2.ToString();
		}
	}

	[SoapDocumentMethod(Action = "urn:Microsoft.Search/Status", RequestNamespace = "urn:Microsoft.Search", ResponseNamespace = "urn:Microsoft.Search")]
	[WebMethod]
	public string Status()
	{
		return "ONLINE";
	}

	private string GetFileExtension(string urlString)
	{
		string text = urlString.Replace("\\", "/");
		int num = 0;
		int num2 = text.Length - 1;
		int num3 = text.LastIndexOf('?');
		if (num3 > 0)
		{
			num2 = num3 - 1;
		}
		int num4 = text.LastIndexOf('#', num2, num2 - num + 1);
		if (num4 > 0)
		{
			num2 = num4 - 1;
		}
		if (num2 <= num)
		{
			return null;
		}
		if (text[num2] == '/')
		{
			return null;
		}
		int num5 = text.IndexOf("://", num, num2 - num + 1);
		if (num5 >= 0)
		{
			num = num5 + 3;
			int num6 = text.IndexOf("/", num, num2 - num + 1);
			if (num6 < 0)
			{
				return null;
			}
			num = num6;
		}
		int num7 = text.LastIndexOf("/", num2, num2 - num + 1);
		if (num7 >= 0)
		{
			num = num7 + 1;
		}
		int num8 = text.LastIndexOf('.', num2, num2 - num + 1);
		if (-1 == num8)
		{
			return null;
		}
		num = num8 + 1;
		return text.Substring(num, num2 - num + 1);
	}

	private void ExtractErrorAndMessage(Exception ex, out string error, out string message)
	{
		if (ex is AllNoiseQueryException)
		{
			error = "ERROR_ALL_NOISE";
			message = ex.Message;
		}
		else if (ex is SearchServiceNotFoundException)
		{
			error = "ERROR_NO_RESPONSE";
			message = ex.Message;
		}
		else if (ex is QueryMalformedException)
		{
			error = "ERROR_BAD_QUERY";
			message = ex.Message;
		}
		else if (ex is ScopeNotFoundException)
		{
			error = "ERROR_BAD_SCOPE";
			message = ex.Message;
		}
		else if (ex is XmlException)
		{
			error = "ERROR_BAD_REQUEST";
			message = ex.Message;
		}
		else if (ex is NoResultsException)
		{
			error = "ERROR_NO_RESULTS_FOUND";
			message = string.Empty;
		}
		else if (ex is MissingQueryException)
		{
			error = "ERROR_NO_QUERY";
			message = string.Empty;
		}
		else if (ex is QueryWebServiceMissingProps)
		{
			error = "ERROR_BAD_QUERY";
			message = ex.Message;
		}
		else if (ex is UnauthorizedAccessException || ex is ThreadAbortException)
		{
			error = "ERROR_NO_AUTHORIZATION";
			message = new UnauthorizedAccessException().Message;
			if (ex is ThreadAbortException)
			{
				Thread.ResetAbort();
			}
		}
		else
		{
			error = "ERROR_SERVER";
			message = ex.GetType().ToString();
		}
	}

	private void ThrowSoapException(Exception ex)
	{
		ULS.SendTraceTag(1684944688u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Exception caught in QueryService class.  Exception message: {0}.  Stack: {1}.", ex.Message, ex.StackTrace);
		string message = ex.GetType().ToString();
		XmlDocument xmlDocument = new XmlDocument();
		XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, SoapException.DetailElementName.Name, SoapException.DetailElementName.Namespace);
		bool flag = true;
		if (ex is AllNoiseQueryException)
		{
			XmlNode xmlNode2 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode2.InnerText = "ERROR_ALL_NOISE";
			xmlNode.AppendChild(xmlNode2);
			message = ex.Message;
		}
		else if (ex is SearchServiceNotFoundException)
		{
			XmlNode xmlNode3 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode3.InnerText = "ERROR_NO_RESPONSE";
			xmlNode.AppendChild(xmlNode3);
			message = ex.Message;
		}
		else if (ex is QueryMalformedException)
		{
			XmlNode xmlNode4 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode4.InnerText = "ERROR_BAD_QUERY";
			xmlNode.AppendChild(xmlNode4);
			message = ex.Message;
		}
		else if (ex is InvalidPropertyException)
		{
			XmlNode xmlNode5 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode5.InnerText = "ERROR_BAD_PROPERTY";
			xmlNode.AppendChild(xmlNode5);
			message = ex.Message;
		}
		else if (ex is ScopeNotFoundException)
		{
			XmlNode xmlNode6 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode6.InnerText = "ERROR_BAD_SCOPE";
			xmlNode.AppendChild(xmlNode6);
			message = ex.Message;
		}
		else if (ex is UnauthorizedAccessException || ex is ThreadAbortException)
		{
			XmlNode xmlNode7 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode7.InnerText = "ERROR_NO_AUTHORIZATION";
			xmlNode.AppendChild(xmlNode7);
			message = new UnauthorizedAccessException().Message;
			if (ex is ThreadAbortException)
			{
				Thread.ResetAbort();
			}
		}
		else if (ex is COMException)
		{
			COMException ex2 = ex as COMException;
			XmlNode xmlNode8 = xmlDocument.CreateNode(XmlNodeType.Element, "errorcode", SoapNamespace);
			xmlNode8.InnerText = "0x" + ex2.ErrorCode.ToString("x8");
			xmlNode.AppendChild(xmlNode8);
		}
		else if (ex is XmlException)
		{
			flag = false;
			XmlException ex3 = ex as XmlException;
			XmlNode xmlNode9 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode9.InnerText = "ERROR_BAD_REQUEST";
			xmlNode.AppendChild(xmlNode9);
			xmlNode9 = xmlDocument.CreateNode(XmlNodeType.Element, "linenumber", SoapNamespace);
			xmlNode9.InnerText = ex3.LineNumber.ToString();
			xmlNode.AppendChild(xmlNode9);
			xmlNode9 = xmlDocument.CreateNode(XmlNodeType.Element, "lineposition", SoapNamespace);
			xmlNode9.InnerText = ex3.LinePosition.ToString();
			xmlNode.AppendChild(xmlNode9);
			message = ex.Message;
		}
		else if (ex is MissingQueryException)
		{
			XmlNode xmlNode10 = xmlDocument.CreateNode(XmlNodeType.Element, "error", SoapNamespace);
			xmlNode10.InnerText = "ERROR_NO_QUERY";
			xmlNode.AppendChild(xmlNode10);
		}
		throw new SoapException(message, flag ? SoapException.ServerFaultCode : SoapException.ClientFaultCode, SPAlternateUrl.ContextUri.AbsoluteUri, xmlNode);
	}

	private string MapColumnType(TypeCode Type)
	{
		switch (Type)
		{
		case TypeCode.Boolean:
			return "Boolean";
		case TypeCode.Char:
			return "String";
		case TypeCode.DateTime:
			return "DateTime";
		case TypeCode.Decimal:
			return "Decimal";
		case TypeCode.Double:
			return "Double";
		case TypeCode.SByte:
		case TypeCode.Int16:
		case TypeCode.Int32:
			return "Int32";
		case TypeCode.Int64:
			return "Int64";
		case TypeCode.Single:
			return "Single";
		case TypeCode.String:
			return "String";
		case TypeCode.Byte:
		case TypeCode.UInt16:
		case TypeCode.UInt32:
			return "UInt32";
		case TypeCode.UInt64:
			return "UInt64";
		default:
			return Type.ToString();
		}
	}
}
