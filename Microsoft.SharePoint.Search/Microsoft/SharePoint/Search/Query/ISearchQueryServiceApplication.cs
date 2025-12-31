using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISearchQueryServiceApplication
{
	[OperationContract]
	string GetSearchTerms(KeywordQueryProperties properties);

	[OperationContract]
	ResultTableCollection Execute(QueryProperties properties);
}
