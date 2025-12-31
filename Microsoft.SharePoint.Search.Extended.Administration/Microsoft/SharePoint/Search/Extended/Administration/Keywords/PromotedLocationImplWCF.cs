using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotedLocationImplWCF : PromotedItemImplWCF, PromotedLocation, PromotedItem, Identifiable, IComparable<PromotedItem>
{
	public Uri Uri
	{
		get
		{
			if (base.Spec == null)
			{
				return null;
			}
			return new Uri(base.Spec);
		}
		set
		{
			base.Spec = ((value != null) ? value.ToString() : null);
		}
	}

	public PromotedLocationImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, long id, DateTime lastChanged, Uri location)
		: base(serviceLocator, promotion, id, lastChanged, (location != null) ? location.ToString() : null)
	{
	}

	public PromotedLocationImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, Uri location)
		: this(serviceLocator, promotion, -1L, DateTime.Now, location)
	{
	}

	public PromotedLocationImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, PromotedItemDTO dto)
		: this(serviceLocator, promotion, dto.Id, dto.LastChanged, new Uri(dto.PromotedItemSpec))
	{
	}
}
