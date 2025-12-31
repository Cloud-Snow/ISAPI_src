using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Linguistics;

internal class TermEntityExtractorImpl : ServiceClient<ServiceLocator<TermEntityExtractorService>, TermEntityExtractorService>, TermEntityExtractor, EntityExtractor<TermCollection>
{
	private readonly LinguisticsIdentifierDTO linguisticsID;

	public string Name { get; private set; }

	public TermCollection Exclusions => new TermCollectionImpl<ServiceLocator<TermEntityExtractorService>, TermEntityExtractorService>(linguisticsID, LinguisticTermType.EXCLUSION, serviceLocator);

	public TermCollection Inclusions => new TermCollectionImpl<ServiceLocator<TermEntityExtractorService>, TermEntityExtractorService>(linguisticsID, LinguisticTermType.INCLUSION, serviceLocator);

	public Language Language { get; private set; }

	public TermEntityExtractorImpl(LinguisticsIdentifierDTO id, ServiceLocator<TermEntityExtractorService> serviceLocator)
		: base(serviceLocator)
	{
		Name = id.Name;
		Language = id.Language;
		linguisticsID = id;
	}
}
