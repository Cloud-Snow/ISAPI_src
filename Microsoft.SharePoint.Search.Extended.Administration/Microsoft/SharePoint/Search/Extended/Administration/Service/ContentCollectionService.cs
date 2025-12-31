using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal interface ContentCollectionService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContentCollectionDTO AddCollection(ContentCollectionDTO collection);

	[OperationContract]
	ContentCollectionDTO GetCollection(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ContentCollectionDTO> GetAllCollections();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void ModifyCollection(ContentCollectionDTO collection);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<string> GetAllPipelines();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool DeleteCollection(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void ClearCollection(string collectionName, bool resumeFeeding);
}
