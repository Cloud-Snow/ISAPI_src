using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class BestBetImplWCF : ManagedResultImplWCF<BestBet>, BestBet, ManagedResult, SearchSetting, Describable, Identifiable, IComparable<BestBet>
{
	internal BestBetImplWCF(ServiceLocator<KeywordService> context, Keyword keyword, long id, DateTime change, string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end)
		: base(context, keyword, id, change, name, description, teaser, teaserContentType, uri, position, start, end)
	{
	}

	public BestBetImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, ManagedResultDTO added)
		: this(serviceLocator, keyword, added.Id, added.LastChanged, added.Name, added.Description, added.Teaser, added.TeaserContentType, added.Uri, added.Position, added.ValidFrom, added.ValidTo)
	{
	}
}
