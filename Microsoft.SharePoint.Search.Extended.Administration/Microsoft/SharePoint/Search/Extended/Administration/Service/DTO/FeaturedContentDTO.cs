using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class FeaturedContentDTO : ManagedResultDTO
{
	public FeaturedContentDTO(long kwid, string name, string description, long id, string teaser, string tctype, Uri uri, short? pos, DateTime changed, SearchSettingGroupDTO groupId, DateTime? start, DateTime? end)
		: base(kwid, name, description, id, teaser, tctype, uri, pos, changed, groupId, start, end)
	{
	}

	public FeaturedContentDTO(ManagedResult ss)
		: this(ss.Keyword.Id, ss.Name, ss.Description, ss.Id, ss.Teaser, ss.TeaserContentType, ss.Uri, ss.Position, ss.LastChanged, new SearchSettingGroupDTO(ss.Keyword.Group), ss.StartDate, ss.EndDate)
	{
	}
}
