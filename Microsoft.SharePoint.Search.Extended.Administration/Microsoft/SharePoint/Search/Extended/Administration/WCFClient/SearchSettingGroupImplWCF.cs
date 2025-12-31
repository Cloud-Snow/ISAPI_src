using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class SearchSettingGroupImplWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>, SearchSettingGroup, IComparable<SearchSettingGroup>, Describable, Identifiable, Updatable
{
	private string description;

	private string name;

	public ContextCollection Contexts { get; private set; }

	public KeywordCollection Keywords { get; private set; }

	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
			UpdateProperty();
		}
	}

	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
			UpdateProperty();
		}
	}

	public ICollection<Promotion> Promotions => GetPromotions(null);

	public ICollection<Promotion> PromotionsWithKeyword => GetPromotionsWithKeyword(null);

	public PromotionCollection PromotionsWithoutKeyword => GetPromotionsWithoutKeyword(null);

	public ICollection<BestBet> BestBets => GetBestBets(null);

	public ICollection<BestBet> BestBetsWithKeyword => GetBestBetsWithKeyword(null);

	public BestBetCollection BestBetsWithoutKeyword => GetBestBetsWithoutKeyword(null);

	public ICollection<FeaturedContent> FeaturedContent => GetFeaturedContent(null);

	public ICollection<FeaturedContent> FeaturedContentWithKeyword => GetFeaturedContentWithKeyword(null);

	public FeaturedContentCollection FeaturedContentWithoutKeyword => GetFeaturedContentWithoutKeyword(null);

	public SearchSettingGroupImplWCF(ServiceLocator<KeywordService> handle, SearchSettingGroupDTO dto)
		: this(handle, dto.Id, dto.Name, dto.Description, dto.LastChanged)
	{
	}

	private SearchSettingGroupImplWCF(ServiceLocator<KeywordService> serviceLocator, long id, string name, string description, DateTime lastChanged)
		: base(serviceLocator, id, lastChanged)
	{
		this.name = name;
		this.description = description;
		Contexts = domainObjectFactory.CreateContextCollection(this, serviceLocator, null, null);
		Keywords = domainObjectFactory.CreateKeywordCollection(this, serviceLocator, null);
	}

	public int CompareTo(SearchSettingGroup other)
	{
		return Name.CompareTo(other.Name);
	}

	public void UpdateProperty()
	{
		SearchSettingGroupDTO group = dtoFactory.CreateSearchSettingGroupDTO(this);
		base.LastChanged = interceptor.Execute(() => base.Service.UpdateSearchSettingGroup(group).LastChanged.ToLocalTime());
	}

	public ContextCollection GetContexts(string filter)
	{
		return domainObjectFactory.CreateContextCollection(this, serviceLocator, filter, null);
	}

	public KeywordCollection GetKeywords(string filter)
	{
		return domainObjectFactory.CreateKeywordCollection(this, serviceLocator, filter);
	}

	public ICollection<Promotion> GetPromotions(string filter)
	{
		return GetSearchSettingsWithKeyword<Promotion>(filter, includeGlobal: true);
	}

	public ICollection<Promotion> GetPromotionsWithKeyword(string filter)
	{
		return GetSearchSettingsWithKeyword<Promotion>(filter, includeGlobal: false);
	}

	public PromotionCollection GetPromotionsWithoutKeyword(string filter)
	{
		return domainObjectFactory.CreatePromotionCollection(GetEmptyKeyword(), serviceLocator, filter);
	}

	public ICollection<BestBet> GetBestBets(string filter)
	{
		return GetSearchSettingsWithKeyword<BestBet>(filter, includeGlobal: true);
	}

	public ICollection<BestBet> GetBestBetsWithKeyword(string filter)
	{
		return GetSearchSettingsWithKeyword<BestBet>(filter, includeGlobal: false);
	}

	public BestBetCollection GetBestBetsWithoutKeyword(string filter)
	{
		return domainObjectFactory.CreateBestBetCollection(GetEmptyKeyword(), serviceLocator, filter);
	}

	public ICollection<FeaturedContent> GetFeaturedContent(string filter)
	{
		return GetSearchSettingsWithKeyword<FeaturedContent>(filter, includeGlobal: true);
	}

	public ICollection<FeaturedContent> GetFeaturedContentWithKeyword(string filter)
	{
		return GetSearchSettingsWithKeyword<FeaturedContent>(filter, includeGlobal: false);
	}

	public FeaturedContentCollection GetFeaturedContentWithoutKeyword(string filter)
	{
		return domainObjectFactory.CreateFeaturedContentCollection(GetEmptyKeyword(), serviceLocator, filter);
	}

	internal Keyword GetEmptyKeyword()
	{
		return ((KeywordCollectionImplWCF)Keywords).GetEmptyKeyword();
	}

	public ICollection<T> GetSearchSettingsWithKeyword<T>(string filter, bool includeGlobal) where T : SearchSetting
	{
		return domainObjectFactory.CreateSearchSettingWithKeywordCollection<T>(this, serviceLocator, filter, includeGlobal);
	}
}
