using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class PromotedLocationDTO : PromotedItemDTO
{
	public PromotedLocationDTO(long promotionid, string name, string description, long id, DateTime changed, SearchSettingGroupDTO groupId, string uri)
		: base(promotionid, uri, name, description, id, changed, groupId, KeywordItemType.PromotedLocation)
	{
	}
}
