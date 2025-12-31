using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class FeaturedContentImplWCF : ManagedResultImplWCF<FeaturedContent>, FeaturedContent, ManagedResult, SearchSetting, Describable, Identifiable, IComparable<FeaturedContent>
{
	internal FeaturedContentImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, long id, DateTime change, string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end)
		: base(serviceLocator, keyword, id, change, name, description, teaser, teaserContentType, uri, position, start, end)
	{
	}

	public FeaturedContentImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, ManagedResultDTO added)
		: this(serviceLocator, keyword, added.Id, added.LastChanged, added.Name, added.Description, added.Teaser, added.TeaserContentType, added.Uri, added.Position, added.ValidFrom, added.ValidTo)
	{
	}
}
