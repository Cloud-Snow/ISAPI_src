using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotionImplWCF : SearchSettingImplWCF<Promotion>, Promotion, SearchSetting, Describable, Identifiable, IComparable<Promotion>
{
	protected int boostValue;

	public virtual PromotedItemCollection PromotedItems { get; private set; }

	public int BoostValue
	{
		get
		{
			return boostValue;
		}
		set
		{
			boostValue = value;
			UpdateProperty();
		}
	}

	internal PromotionImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, long id, DateTime change, string name, string description, int boostValue, DateTime? start, DateTime? end)
		: base(serviceLocator, keyword, name, description, start, end, id, change)
	{
		this.boostValue = boostValue;
		PromotedItems = domainObjectFactory.CreatePromotedItemCollection(serviceLocator, this);
	}

	public PromotionImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, PromotionDTO dto)
		: this(serviceLocator, keyword, dto.Id, dto.LastChanged, dto.Name, dto.Description, dto.BoostValue, dto.ValidFrom, dto.ValidTo)
	{
	}
}
