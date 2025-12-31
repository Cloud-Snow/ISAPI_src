using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotedItemCollectionImplWCF : ServiceClient<ServiceLocator<KeywordService>, KeywordService>, PromotedItemCollection, ICollection<PromotedItem>, IEnumerable<PromotedItem>, IEnumerable
{
	protected readonly Promotion promotion;

	public Promotion Promotion => promotion;

	public virtual int Count => interceptor.Execute(() => base.Service.CountPromotedItems(promotion.Id));

	public bool IsReadOnly => false;

	public PromotedItemCollectionImplWCF(ServiceLocator<KeywordService> serviceLocator, Promotion promotion)
		: base(serviceLocator)
	{
		this.promotion = promotion;
	}

	public PromotedLocation AddPromotedLocation(Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("The URI cannot be null");
		}
		return (PromotedLocation)AddPromotedItem(new PromotedLocationImplWCF(serviceLocator, promotion, uri));
	}

	public PromotedDocument AddPromotedDocument(string documentId)
	{
		if (documentId == null)
		{
			throw new ArgumentNullException("The document ID cannot be null");
		}
		return (PromotedDocument)AddPromotedItem(new PromotedDocumentImplWCF(serviceLocator, promotion, documentId));
	}

	public PromotedExpression AddPromotedExpression(string fqlExpression)
	{
		if (fqlExpression == null)
		{
			throw new ArgumentNullException("The FQL expression cannot be null");
		}
		return (PromotedExpression)AddPromotedItem(new PromotedExpressionImplWCF(serviceLocator, promotion, fqlExpression));
	}

	protected virtual PromotedItem AddPromotedItem(PromotedItem item)
	{
		PromotedItemDTO itemDTO = dtoFactory.CreatePromotedItemDTO(item);
		PromotedItemDTO promotedItemDTO = interceptor.Execute(() => base.Service.AddPromotedItem(itemDTO), ErrorCodeRes.PromotedItemAlreadyExistsError, ((PromotedItemImplWCF)item).Spec, item.Promotion.Name);
		promotion.LastChanged = promotedItemDTO.LastChanged.ToLocalTime();
		return domainObjectFactory.CreatePromotedItem(promotedItemDTO, serviceLocator, promotion);
	}

	public virtual void Add(PromotedItem item)
	{
		item = AddPromotedItem(item);
	}

	public virtual void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemovePromotedItems(promotion.Id);
		});
	}

	public virtual bool Contains(PromotedItem item)
	{
		if (item.Promotion.Equals(promotion))
		{
			return interceptor.Execute(() => base.Service.ContainsPromotedItem(item.Id, item.Promotion.Id));
		}
		return false;
	}

	public void CopyTo(PromotedItem[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public virtual bool Remove(PromotedItem item)
	{
		return interceptor.Execute(() => base.Service.RemovePromotedItem(item.Id, item.Promotion.Id));
	}

	public virtual IEnumerator<PromotedItem> GetEnumerator()
	{
		List<PromotedItem> list = new List<PromotedItem>();
		IList<PromotedItemDTO> list2 = interceptor.Execute(() => base.Service.GetPromotedItems(promotion.Id));
		foreach (PromotedItemDTO item in list2)
		{
			list.Add(domainObjectFactory.CreatePromotedItem(item, serviceLocator, promotion));
		}
		return list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public virtual IEnumerator<PromotedDocument> GetPromotedDocumentEnumerator()
	{
		List<PromotedDocument> list = new List<PromotedDocument>();
		IList<PromotedDocumentDTO> list2 = interceptor.Execute(() => base.Service.GetPromotedDocuments(promotion.Id));
		foreach (PromotedDocumentDTO item in list2)
		{
			list.Add((PromotedDocument)domainObjectFactory.CreatePromotedItem(item, serviceLocator, promotion));
		}
		return list.GetEnumerator();
	}

	public virtual IEnumerator<PromotedExpression> GetPromotedExpressionEnumerator()
	{
		List<PromotedExpression> list = new List<PromotedExpression>();
		IList<PromotedExpressionDTO> list2 = interceptor.Execute(() => base.Service.GetPromotedExpressions(promotion.Id));
		foreach (PromotedExpressionDTO item in list2)
		{
			list.Add((PromotedExpression)domainObjectFactory.CreatePromotedItem(item, serviceLocator, promotion));
		}
		return list.GetEnumerator();
	}

	public virtual IEnumerator<PromotedLocation> GetPromotedLocationEnumerator()
	{
		List<PromotedLocation> list = new List<PromotedLocation>();
		IList<PromotedLocationDTO> list2 = interceptor.Execute(() => base.Service.GetPromotedLocations(promotion.Id));
		foreach (PromotedLocationDTO item in list2)
		{
			list.Add((PromotedLocation)domainObjectFactory.CreatePromotedItem(item, serviceLocator, promotion));
		}
		return list.GetEnumerator();
	}
}
