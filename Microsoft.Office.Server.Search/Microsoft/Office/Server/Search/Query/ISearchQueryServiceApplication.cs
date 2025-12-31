using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Monitoring;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISearchQueryServiceApplication
{
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="properties"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	string GetSearchTerms(KeywordQueryProperties properties);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.ResultTableCollection" />
	/// .</returns>
	/// <param name="properties"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	ResultTableCollection Execute(QueryProperties properties);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.PropertyInformation" />
	/// .</returns>
	/// <param name="properties"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	PropertyInformation[] GetProperties(QueryProperties properties);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.ScopeInformation" />
	/// .</returns>
	/// <param name="properties"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	ScopeInformation[] GetScopes(QueryProperties properties);

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Specialized.StringCollection" />
	/// .</returns>
	/// <param name="properties"></param>
	/// <param name="iNumberOfSuggestions"></param>
	/// <param name="fPreQuerySuggestions"></param>
	/// <param name="fHitHighlighting"></param>
	/// <param name="fCapitalizeFirstLetters"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete]
	[OperationContract]
	StringCollection GetQuerySuggestions(QueryProperties properties, int iNumberOfSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.HighlightedString" />
	/// .</returns>
	/// <param name="properties"></param>
	/// <param name="strValue"></param>
	/// <param name="fLastTermByPrefix"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	HighlightedString HighlightStringValue(QueryProperties properties, string strValue, bool fLastTermByPrefix);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	HighlightedString HighlightStringValueQuerySuggestions(QueryProperties properties, string strValue, bool fLastTermByPrefix);

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	/// <param name="url"></param>
	/// <param name="referenceDate"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	int[] GetClickFrequenciesForUrl(string url, DateTime referenceDate);

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="url"></param>
	/// <param name="topCount"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	string[] GetTopQueryStringsForUrl(string url, int topCount);

	/// <param name="Info"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete("This method is obsolete. Please use the RecordPageClick interface instead.", false)]
	[OperationContract]
	void RecordClick(QueryInfo Info);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	void RecordPageClick(QueryLogPageClick click, QueryLogImmediacyInfo immediacy);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.SearchServiceApplicationInfo" />
	/// .</returns>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	SearchServiceApplicationInfo GetSearchServiceApplicationInfo();

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="buffer"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete("This method is obsolete. Please use the ISearchHealthMonitoringServiceApplication interface instead.", false)]
	[OperationContract]
	bool RecordUIQueryDoneEvent(UIQueryLatencyDataBuffer buffer);

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="buffer"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete("This method is obsolete. Please use the ISearchHealthMonitoringServiceApplication interface instead.", false)]
	[OperationContract]
	bool RecordWebPartQueryDoneEvent(WebPartQueryLatencyDataBuffer buffer);

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="buffer"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete("This method is obsolete. Please use the ISearchHealthMonitoringServiceApplication interface instead.", false)]
	[OperationContract]
	bool RecordOMQueryDoneEvent(OMQueryLatencyDataBuffer buffer);

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="buffer"></param>
	[FaultContract(typeof(SearchServiceApplicationFault))]
	[Obsolete("This method is obsolete. Please use the ISearchHealthMonitoringServiceApplication interface instead.", false)]
	[OperationContract]
	bool RecordQueryErrorEvent(QueryErrorDataBuffer buffer);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	QuerySuggestionResults GetQuerySuggestionsWithResults(QueryProperties properties, int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	QueryAutoCompletionResults GetQueryCompletions(QueryProperties properties, int numberOfCompletions, string sources, int cursorPosition);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	List<Uri> GetImsEndpointAddresses();
}
