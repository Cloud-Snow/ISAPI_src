using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class PromotedItemImplWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>, PromotedItem, Identifiable, IComparable<PromotedItem>, Updatable
{
	private string spec;

	private readonly Promotion promotion;

	public Promotion Promotion => promotion;

	public string Spec
	{
		get
		{
			return spec;
		}
		set
		{
			spec = value;
			UpdateProperty();
		}
	}

	protected PromotedItemImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, long id, DateTime lastChanged, string spec)
		: base(serviceLocator, id, lastChanged)
	{
		this.spec = spec;
		this.promotion = promotion;
	}

	public int CompareTo(PromotedItem other)
	{
		return spec.CompareTo(((PromotedItemImplWCF)other).spec);
	}

	public void UpdateProperty()
	{
		PromotedItemDTO dto = dtoFactory.CreatePromotedItemDTO(this);
		base.LastChanged = interceptor.Execute(() => base.Service.UpdatePromotedItem(dto)).LastChanged.ToLocalTime();
	}

	public KeywordItemType GetItemType()
	{
		if (this is PromotedLocation)
		{
			return KeywordItemType.PromotedLocation;
		}
		if (this is PromotedDocument)
		{
			return KeywordItemType.PromotedDocument;
		}
		if (this is PromotedExpression)
		{
			return KeywordItemType.PromotedExpression;
		}
		throw new NotSupportedException("Unknown promoted item type: " + GetType());
	}
}
