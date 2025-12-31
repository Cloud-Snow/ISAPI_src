using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal abstract class PromotedItemDTO : CommonDTOMembers
{
	[DataMember]
	public string PromotedItemSpec;

	[DataMember]
	public long PromotionId;

	[DataMember]
	public KeywordItemType PromotedItemType;

	protected PromotedItemDTO(long promotionid, string spec, string name, string description, long id, DateTime changed, SearchSettingGroupDTO group, KeywordItemType type)
		: base(name, description, id, changed, group)
	{
		PromotionId = promotionid;
		PromotedItemSpec = spec;
		PromotedItemType = type;
	}
}
