using System;
using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.Office.Server.Search.Query.Pipeline;

namespace Microsoft.Office.Server.Search.Administration.Query;

[ServiceContract]
public interface IQuerypipelineManager
{
	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void AddResultSource(SourceRecord source);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void DeleteResultSource(string sourceName, SearchObjectOwner owner);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	SourceRecord UpdateResultSource(SourceRecord source);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	DateTime? UpdateResultSourceActiveValue(Guid sourceId, SearchObjectOwner owner, bool active);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	SourceRecord GetResultSourceById(Guid sourceId, SearchObjectOwner owner);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	SourceRecord GetResultSourceByName(string name, SearchObjectOwner owner);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	List<SourceRecord> GetResultSourceList(SearchObjectFilter filter, bool includeInactive);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	List<SourceRecord> GetResultSourceListWithDefault(SearchObjectFilter filter, bool includeInactive, out SourceRecord defaultSource);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	SourceRecord GetDefaultResultSource(SearchObjectOwner owner);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	SourceRecord UpdateDefaultResultSource(Guid sourceId, SearchObjectOwner owner);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	List<SearchProvider> GetSearchProviderList();

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	IDictionary<Guid, string> GetResultSourceNamesByIds(IEnumerable<Guid> sourceIds);
}
