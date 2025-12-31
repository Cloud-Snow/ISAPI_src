using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class SearchSettingGroupDTO
{
	[DataMember]
	public string Name;

	[DataMember]
	public string Description;

	[DataMember]
	public long Id;

	[DataMember]
	public DateTime LastChanged;

	public SearchSettingGroupDTO(SearchSettingGroup group)
		: this(group.Name, group.Description, group.Id, group.LastChanged)
	{
	}

	public SearchSettingGroupDTO(long groupId)
		: this(null, null, groupId, DateTime.Now)
	{
	}

	public SearchSettingGroupDTO(string name, string description, long id, DateTime change)
	{
		Name = name;
		Description = description;
		Id = id;
		LastChanged = change;
	}
}
