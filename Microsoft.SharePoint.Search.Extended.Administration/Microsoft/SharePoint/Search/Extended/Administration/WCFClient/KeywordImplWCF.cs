using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class KeywordImplWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>, Keyword, IComparable<Keyword>, Identifiable, Updatable
{
	internal const string EmptyKeyword = "__no_keyword__";

	private string definition;

	private string term;

	public SearchSettingGroup Group { get; private set; }

	public virtual SynonymCollection Synonyms { get; private set; }

	public virtual BestBetCollection BestBets { get; private set; }

	public virtual PromotionCollection Promotions { get; private set; }

	public virtual FeaturedContentCollection FeaturedContent { get; private set; }

	public string Definition
	{
		get
		{
			return definition;
		}
		set
		{
			definition = value;
			UpdateProperty();
		}
	}

	public string Term
	{
		get
		{
			return term;
		}
		set
		{
			term = value;
			UpdateProperty();
		}
	}

	public KeywordImplWCF(ServiceLocator<KeywordService> serviceLocator, KeywordDTO dto)
		: base(serviceLocator, dto.Id, dto.LastChanged)
	{
		Group = domainObjectFactory.CreateSearchSettingGroup(serviceLocator, dto.Group);
		term = dto.Name;
		definition = dto.Description;
		Synonyms = domainObjectFactory.CreateSynonymCollection(this, serviceLocator);
		BestBets = domainObjectFactory.CreateBestBetCollection(this, serviceLocator, null);
		Promotions = domainObjectFactory.CreatePromotionCollection(this, serviceLocator, null);
		FeaturedContent = domainObjectFactory.CreateFeaturedContentCollection(this, serviceLocator, null);
	}

	public int CompareTo(Keyword other)
	{
		if (other == null)
		{
			throw new ArgumentNullException("The keyword cannot be null");
		}
		return term.CompareTo(other.Term);
	}

	public void UpdateProperty()
	{
		Func<KeywordDTO> target = () => base.Service.UpdateKeyword(dtoFactory.CreateKeywordDTO(this));
		base.LastChanged = interceptor.Execute(target).LastChanged.ToLocalTime();
	}

	public virtual Synonym AddSynonym(string synonymTerm)
	{
		return AddSynonym(synonymTerm, SynonymExpansionType.TwoWay);
	}

	public virtual bool RemoveSynonym(string synonymTerm)
	{
		if (synonymTerm == null)
		{
			throw new ArgumentNullException("The synonym term cannot be null");
		}
		return Synonyms.RemoveSynonym(synonymTerm);
	}

	public virtual Synonym AddSynonym(string synonymTerm, SynonymExpansionType type)
	{
		if (synonymTerm == null)
		{
			throw new ArgumentNullException("The synonym term cannot be null");
		}
		return Synonyms.AddSynonym(synonymTerm, type);
	}

	public virtual BestBet AddBestBet(string bestBetName)
	{
		return AddBestBet(bestBetName, null);
	}

	public virtual bool RemoveBestBet(string bestBetName)
	{
		if (bestBetName == null)
		{
			throw new ArgumentNullException("The name of the Best Bet cannot be null");
		}
		return BestBets.RemoveBestBet(bestBetName);
	}

	public virtual BestBet AddBestBet(string bestBetName, Uri uri)
	{
		return AddBestBet(bestBetName, null, uri);
	}

	public virtual BestBet AddBestBet(string bestBetName, string htmlTeaser, Uri uri)
	{
		if (bestBetName == null)
		{
			throw new ArgumentNullException("The name of the Best Bet cannot be null");
		}
		return BestBets.AddBestBet(bestBetName, null, htmlTeaser, "text/html", uri, 0, null, null, null);
	}

	public virtual Promotion AddPromotion(string promotionName)
	{
		if (promotionName == null)
		{
			throw new ArgumentNullException("The name of the Promotion cannot be null");
		}
		return Promotions.AddPromotion(promotionName);
	}

	public virtual bool RemovePromotion(string promotionName)
	{
		if (promotionName == null)
		{
			throw new ArgumentNullException("The name of the Promotion cannot be null");
		}
		return Promotions.RemovePromotion(promotionName);
	}

	public virtual FeaturedContent AddFeaturedContent(string featuredContentName)
	{
		if (featuredContentName == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		return FeaturedContent.AddFeaturedContent(featuredContentName);
	}

	public virtual bool RemoveFeaturedContent(string featuredContentName)
	{
		if (featuredContentName == null)
		{
			throw new ArgumentNullException("The name of the Featured Content cannot be null");
		}
		return FeaturedContent.RemoveFeaturedContent(featuredContentName);
	}
}
