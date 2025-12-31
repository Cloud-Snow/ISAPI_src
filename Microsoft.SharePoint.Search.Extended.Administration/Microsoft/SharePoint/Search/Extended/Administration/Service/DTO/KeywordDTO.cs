using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class KeywordDTO : CommonDTOMembers
{
	[DataMember]
	public IList<SearchSettingDTO> SearchSettings;

	public KeywordDTO(string name, string description, long id, DateTime changed, SearchSettingGroupDTO group)
		: base(name, description, id, changed, group)
	{
	}

	public KeywordDTO(Keyword kw)
		: this(kw.Term, kw.Definition, kw.Id, kw.LastChanged, new SearchSettingGroupDTO(kw.Group))
	{
	}
}
