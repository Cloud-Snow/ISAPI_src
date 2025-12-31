using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal abstract class ManagedResultDTO : SearchSettingDTO
{
	[DataMember]
	public string Teaser;

	[DataMember]
	public string TeaserContentType;

	[DataMember]
	public Uri Uri;

	[DataMember]
	public short? Position;

	protected ManagedResultDTO(long kwid, string name, string description, long id, string teaser, string tctype, Uri uri, short? pos, DateTime changed, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
		: base(kwid, name, description, id, changed, group, start, end)
	{
		Teaser = teaser;
		TeaserContentType = tctype;
		Uri = uri;
		Position = pos ?? short.MaxValue;
	}

	protected ManagedResultDTO(ManagedResult ss)
		: this(ss.Keyword.Id, ss.Name, ss.Description, ss.Id, ss.Teaser, ss.TeaserContentType, ss.Uri, ss.Position, ss.LastChanged, new SearchSettingGroupDTO(ss.Keyword.Group), ss.StartDate, ss.EndDate)
	{
	}
}
