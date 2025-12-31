using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class PromotionDTO : SearchSettingDTO
{
	[DataMember]
	public int BoostValue;

	[DataMember]
	public IList<PromotedItemDTO> PromotedItems;

	public PromotionDTO(long kwid, string name, string description, long id, int boostValue, SearchSettingGroupDTO groupId, DateTime? start, DateTime? end, DateTime changed)
		: base(kwid, name, description, id, changed, groupId, start, end)
	{
		BoostValue = boostValue;
	}

	public PromotionDTO(Promotion p)
		: this(p.Keyword.Id, p.Name, p.Description, p.Id, p.BoostValue, new SearchSettingGroupDTO(p.Keyword.Group), p.StartDate, p.EndDate, p.LastChanged)
	{
	}
}
