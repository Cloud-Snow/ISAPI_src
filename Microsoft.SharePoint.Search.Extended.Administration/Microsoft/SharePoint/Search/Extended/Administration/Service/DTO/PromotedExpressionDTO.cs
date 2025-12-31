using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class PromotedExpressionDTO : PromotedItemDTO
{
	public PromotedExpressionDTO(long promotionid, string name, string description, long id, DateTime changed, SearchSettingGroupDTO group, string fql)
		: base(promotionid, fql, name, description, id, changed, group, KeywordItemType.PromotedExpression)
	{
	}
}
