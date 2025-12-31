using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query.Rules;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IQueryRuleOperations
{
	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	QueryRuleCollection GetQueryRules(SearchObjectFilter querRuleFilter);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	QueryRuleCollection GetQueryRulesBatched(SearchObjectFilter queryRuleFilter, int batchSize, int start, out int totalRules);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void RemoveQueryRule(QueryRule queryRule);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void CommitQueryRule(ref QueryRule queryRule);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void CommitQueryRuleGroup(ref QueryRuleGroup queryRuleGroup);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void RemoveQueryRuleGroup(QueryRuleGroup queryRuleGroup);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	QueryRuleGroupCollection GetQueryRuleGroups(SearchObjectFilter queryRuleGroupFilter);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	QueryRuleGroupCollection GetQueryRuleGroupsBatched(SearchObjectFilter queryRuleGroupFilter, int batchSize, int start, out int totalRuleGroups);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	IEnumerable<string> GetExistingResultTableTypes(SearchObjectFilter queryRuleFilter);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void UpdateQueryRuleActiveStatus(QueryRule queryRule);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	BestBetCollection GetBestBets(SearchObjectFilter bestBetFilter);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void RemoveBestBet(BestBet bestBet);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void CommitBestBet(ref BestBet bestBet);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	UserSegmentCollection GetUserSegments(SearchObjectFilter userSegmentFilter);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void CommitUserSegment(ref UserSegment userSegment);

	[FaultContract(typeof(Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault))]
	[OperationContract]
	void RemoveUserSegment(UserSegment userSegment);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	List<QueryParameterSpecification> GetQueryParameterSpecification(SearchObjectFilter filter);

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	List<QueryParameterSpecification> GetUpdatedQueryParameterSpecifications(List<Guid> owners, DateTime fromTimestamp);
}
