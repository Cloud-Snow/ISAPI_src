using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotedDocumentImplWCF : PromotedItemImplWCF, PromotedDocument, PromotedItem, Identifiable, IComparable<PromotedItem>
{
	public string DocumentId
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

	public PromotedDocumentImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, long id, DateTime lastChanged, string documentId)
		: base(serviceLocator, promotion, id, lastChanged, documentId)
	{
	}

	public PromotedDocumentImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, string documentId)
		: this(serviceLocator, promotion, -1L, DateTime.Now, documentId)
	{
	}

	public PromotedDocumentImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion, PromotedItemDTO item)
		: this(serviceLocator, promotion, item.Id, item.LastChanged, item.PromotedItemSpec)
	{
	}
}
