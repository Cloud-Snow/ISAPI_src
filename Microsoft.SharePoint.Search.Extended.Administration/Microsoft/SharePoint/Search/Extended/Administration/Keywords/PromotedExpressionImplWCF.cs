using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotedExpressionImplWCF : PromotedItemImplWCF, PromotedExpression, PromotedItem, Identifiable, IComparable<PromotedItem>
{
	public string Fql
	{
		get
		{
			return base.Spec;
		}
		set
		{
			base.Spec = value;
		}
	}

	internal PromotedExpressionImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, long id, DateTime lastChanged, string fql)
		: base(serviceLocator, promotion, id, lastChanged, fql)
	{
	}

	internal PromotedExpressionImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, string fql)
		: this(serviceLocator, promotion, -1L, DateTime.Now, fql)
	{
	}

	internal PromotedExpressionImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, PromotedItemDTO dto)
		: this(serviceLocator, promotion, dto.Id, dto.LastChanged, dto.PromotedItemSpec)
	{
	}
}
