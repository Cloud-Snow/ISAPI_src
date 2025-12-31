using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class FeaturedContentCollectionImplRichWCF : FeaturedContentCollectionImplWCF
{
	private readonly List<FeaturedContent> featuredContent;

	public override FeaturedContent this[string name] => GetFeaturedContent(name);

	public override int Count
	{
		get
		{
			int num = 0;
			if (filter != null)
			{
				List<FeaturedContent>.Enumerator enumerator = featuredContent.GetEnumerator();
				while (enumerator.MoveNext())
				{
					if (enumerator.Current.Name.Contains(filter))
					{
						num++;
					}
				}
				return num;
			}
			return featuredContent.Count;
		}
	}

	public FeaturedContentCollectionImplRichWCF(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
		featuredContent = new List<FeaturedContent>();
		foreach (SearchSettingDTO setting in settings)
		{
			if (setting is FeaturedContentDTO)
			{
				featuredContent.Add((FeaturedContent)domainObjectFactory.CreateSearchSetting(setting, serviceLocator, keyword));
			}
		}
	}

	public override DateTime? RemoveSearchSetting(string name)
	{
		DateTime? result = base.RemoveSearchSetting(name);
		foreach (FeaturedContent item in featuredContent)
		{
			if (item.Name.Equals(name))
			{
				featuredContent.Remove(item);
				break;
			}
		}
		return result;
	}

	public override bool Remove(FeaturedContent fc)
	{
		bool result = base.Remove(fc);
		featuredContent.Remove(fc);
		return result;
	}

	public override void Add(FeaturedContent fc)
	{
		featuredContent.Add(fc);
	}

	public override void Clear()
	{
		base.Clear();
		if (filter != null)
		{
			foreach (FeaturedContent item in featuredContent)
			{
				if (item.Name.Contains(filter))
				{
					featuredContent.Remove(item);
				}
			}
			return;
		}
		featuredContent.Clear();
	}

	public override FeaturedContent GetFeaturedContent(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return null;
		}
		foreach (FeaturedContent item in featuredContent)
		{
			if (item.Name.Equals(name))
			{
				return item;
			}
		}
		return null;
	}

	public override FeaturedContent AddFeaturedContent(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end, Context cx)
	{
		FeaturedContent featuredContent = base.AddFeaturedContent(name, description, teaser, teaserContentType, uri, position, start, end, cx);
		Add(featuredContent);
		return featuredContent;
	}

	public override bool RemoveFeaturedContent(string name)
	{
		return RemoveSearchSetting(name).HasValue;
	}

	public override bool ContainsFeaturedContent(string name)
	{
		if (filter != null && !name.Contains(filter))
		{
			return false;
		}
		foreach (FeaturedContent item in featuredContent)
		{
			if (item.Name.Equals(name))
			{
				return true;
			}
		}
		return false;
	}

	public override IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection, int offset, int count)
	{
		switch (sortField)
		{
		case FeaturedContentSortField.Position:
			if (sortDirection == SortDirection.Ascending)
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s1.Position.CompareTo(s2.Position));
			}
			else
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s2.Position.CompareTo(s1.Position));
			}
			break;
		case FeaturedContentSortField.Name:
			if (sortDirection == SortDirection.Ascending)
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s1.Name.CompareTo(s2.Name));
			}
			else
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s2.Name.CompareTo(s1.Name));
			}
			break;
		case FeaturedContentSortField.EndDate:
			featuredContent.Sort(delegate(FeaturedContent s1, FeaturedContent s2)
			{
				if (!s1.EndDate.HasValue && !s2.EndDate.HasValue)
				{
					return 0;
				}
				if (!s1.EndDate.HasValue)
				{
					return -1;
				}
				if (!s2.EndDate.HasValue)
				{
					return 1;
				}
				DateTime value = s1.EndDate.Value;
				DateTime value2 = s2.EndDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case FeaturedContentSortField.StartDate:
			featuredContent.Sort(delegate(FeaturedContent s1, FeaturedContent s2)
			{
				if (!s1.StartDate.HasValue && !s2.StartDate.HasValue)
				{
					return 0;
				}
				if (!s1.StartDate.HasValue)
				{
					return -1;
				}
				if (!s2.StartDate.HasValue)
				{
					return 1;
				}
				DateTime value = s1.StartDate.Value;
				DateTime value2 = s2.StartDate.Value;
				return (sortDirection != SortDirection.Ascending) ? value2.CompareTo(value) : value.CompareTo(value2);
			});
			break;
		case FeaturedContentSortField.LastChanged:
			if (sortDirection == SortDirection.Ascending)
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s1.LastChanged.CompareTo(s2.LastChanged));
			}
			else
			{
				featuredContent.Sort((FeaturedContent s1, FeaturedContent s2) => s2.LastChanged.CompareTo(s1.LastChanged));
			}
			break;
		}
		if (offset > Count)
		{
			offset = Count;
		}
		if (count > Count)
		{
			count = Count;
		}
		if (offset + count > Count)
		{
			count -= offset;
		}
		return featuredContent.GetRange(offset, count).GetEnumerator();
	}

	public override IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public override IEnumerator<FeaturedContent> GetEnumerator()
	{
		return GetEnumerator(FeaturedContentSortField.Name, SortDirection.Ascending);
	}
}
