using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal abstract class SearchSettingDTO : CommonDTOMembers
{
	[DataMember]
	public IList<ContextDTO> Contexts;

	[DataMember]
	public KeywordDTO keyword;

	[DataMember]
	public DateTime? ValidFrom;

	[DataMember]
	public DateTime? ValidTo;

	protected SearchSettingDTO(KeywordDTO kwdto, string name, string description, long id, DateTime changed, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
		: this(kwdto.Id, name, description, id, changed, group, start, end)
	{
		keyword = kwdto;
	}

	protected SearchSettingDTO(long kwid, string name, string description, long id, DateTime changed, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
		: base(name, description, id, changed, group)
	{
		keyword = new KeywordDTO(null, null, kwid, DateTime.Now, group);
		ValidFrom = start;
		ValidTo = end;
	}
}
