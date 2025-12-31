using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration", IsReference = true)]
internal abstract class CommonDTOMembers
{
	[DataMember]
	public string Name;

	[DataMember]
	public string Description;

	[DataMember]
	public long Id;

	[DataMember]
	public DateTime LastChanged;

	[DataMember]
	public SearchSettingGroupDTO Group;

	protected CommonDTOMembers(string name, string description, long id, DateTime changed, SearchSettingGroupDTO group)
	{
		Name = name;
		Description = description;
		LastChanged = changed;
		Id = id;
		Group = group;
	}
}
