using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Linguistics;

internal class SpellCheckerImpl : ServiceClient<ServiceLocator<SpellCheckerService>, SpellCheckerService>, SpellChecker
{
	private readonly LinguisticsIdentifierDTO linguisticsID;

	public string Name { get; private set; }

	public Language Language { get; private set; }

	public TermCollection Exclusions => new TermCollectionImpl<ServiceLocator<SpellCheckerService>, SpellCheckerService>(linguisticsID, LinguisticTermType.EXCLUSION, serviceLocator);

	public SpellCheckerImpl(LinguisticsIdentifierDTO id, ServiceLocator<SpellCheckerService> serviceLocator)
		: base(serviceLocator)
	{
		linguisticsID = id;
		Name = id.Name;
		Language = id.Language;
	}
}
