using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class PromotedItemCollectionImplRichWCF : PromotedItemCollectionImplWCF
{
	private readonly List<PromotedItem> items;

	public override int Count => items.Count;

	public PromotedItemCollectionImplRichWCF(IEnumerable<PromotedItemDTO> promotedItems, ServiceLocator<KeywordService> serviceLocator, Promotion promotion)
		: base(serviceLocator, promotion)
	{
		items = new List<PromotedItem>();
		foreach (PromotedItemDTO promotedItem in promotedItems)
		{
			items.Add(domainObjectFactory.CreatePromotedItem(promotedItem, serviceLocator, promotion));
		}
	}

	protected override PromotedItem AddPromotedItem(PromotedItem item)
	{
		PromotedItem promotedItem = base.AddPromotedItem(item);
		Add(promotedItem);
		return promotedItem;
	}

	public override void Add(PromotedItem item)
	{
		items.Add(item);
	}

	public override void Clear()
	{
		base.Clear();
		items.Clear();
	}

	public override bool Contains(PromotedItem item)
	{
		foreach (PromotedItem item2 in items)
		{
			if (item2.Id == item.Id && item2.Promotion.Id == item.Promotion.Id)
			{
				return true;
			}
		}
		return false;
	}

	public override bool Remove(PromotedItem item)
	{
		bool result = base.Remove(item);
		items.Remove(item);
		return result;
	}

	public override IEnumerator<PromotedItem> GetEnumerator()
	{
		return items.GetEnumerator();
	}

	public override IEnumerator<PromotedDocument> GetPromotedDocumentEnumerator()
	{
		List<PromotedDocument> list = new List<PromotedDocument>();
		foreach (PromotedItem item in items)
		{
			if (item is PromotedDocument)
			{
				list.Add(item as PromotedDocument);
			}
		}
		return list.GetEnumerator();
	}

	public override IEnumerator<PromotedExpression> GetPromotedExpressionEnumerator()
	{
		List<PromotedExpression> list = new List<PromotedExpression>();
		foreach (PromotedItem item in items)
		{
			if (item is PromotedExpression)
			{
				list.Add(item as PromotedExpression);
			}
		}
		return list.GetEnumerator();
	}

	public override IEnumerator<PromotedLocation> GetPromotedLocationEnumerator()
	{
		List<PromotedLocation> list = new List<PromotedLocation>();
		foreach (PromotedItem item in items)
		{
			if (item is PromotedLocation)
			{
				list.Add(item as PromotedLocation);
			}
		}
		return list.GetEnumerator();
	}
}
