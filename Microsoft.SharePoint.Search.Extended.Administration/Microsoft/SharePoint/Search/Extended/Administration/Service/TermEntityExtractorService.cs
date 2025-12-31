using System.ServiceModel;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal interface TermEntityExtractorService : LinguisticService
{
}
