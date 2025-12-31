using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
[ServiceKnownType(typeof(LinguisticsIdentifierDTO))]
internal interface LinguisticService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<LinguisticsIdentifierDTO> GetAll();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<LinguisticsIdentifierDTO> Get(SortField sortField, SortDirection direction, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool Contains(LinguisticsIdentifierDTO name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void Clean(LinguisticsIdentifierDTO name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void CleanTerms(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> GetAllTerms(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> GetTerms(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType, SortDirection direction, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void AddTerm(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType, string term);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveTerm(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType, string term);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsTerm(LinguisticsIdentifierDTO name, LinguisticTermType linguisticTermType, string term);
}
