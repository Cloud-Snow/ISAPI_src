using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal interface DeploymentService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void Deploy(LinguisticType type);
}
