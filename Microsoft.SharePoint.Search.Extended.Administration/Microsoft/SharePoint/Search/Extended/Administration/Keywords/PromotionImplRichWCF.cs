using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotionImplRichWCF : PromotionImplWCF
{
	private readonly PromotedItemCollection promotedItems;

	public override PromotedItemCollection PromotedItems => promotedItems;

	public PromotionImplRichWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, PromotionDTO dto)
		: base(serviceLocator, keyword, dto.Id, dto.LastChanged, dto.Name, dto.Description, dto.BoostValue, dto.ValidFrom, dto.ValidTo)
	{
		promotedItems = domainObjectFactory.CreatePromotedItemCollection(keyword, serviceLocator, dto.PromotedItems, this);
	}
}
