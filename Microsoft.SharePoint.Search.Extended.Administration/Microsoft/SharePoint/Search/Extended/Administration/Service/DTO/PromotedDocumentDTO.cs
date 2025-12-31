using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class PromotedDocumentDTO : PromotedItemDTO
{
	public PromotedDocumentDTO(long promotionid, string name, string description, long id, DateTime changed, SearchSettingGroupDTO groupId, string docid)
		: base(promotionid, docid, name, description, id, changed, groupId, KeywordItemType.PromotedDocument)
	{
	}
}
