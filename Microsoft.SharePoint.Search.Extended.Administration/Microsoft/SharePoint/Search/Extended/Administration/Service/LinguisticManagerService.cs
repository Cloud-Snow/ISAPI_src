using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
[ServiceKnownType(typeof(LinguisticType))]
internal interface LinguisticManagerService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	LinguisticType GetType(string fullName);
}
