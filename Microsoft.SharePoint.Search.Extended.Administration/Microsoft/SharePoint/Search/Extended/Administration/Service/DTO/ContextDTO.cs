using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class ContextDTO : CommonDTOMembers
{
	[DataMember]
	public ContextExpressionDTO ContextExpressionRoot;

	public ContextDTO(Context cx)
		: base(cx.Name, cx.Description, cx.Id, cx.LastChanged, new SearchSettingGroupDTO(cx.Group))
	{
		if (cx.ContextExpression != null)
		{
			ContextExpressionRoot = new ContextExpressionDTO(cx.ContextExpression);
		}
	}

	public ContextDTO(string name, string description, long id, DateTime change, SearchSettingGroupDTO group, ContextExpressionDTO root)
		: base(name, description, id, change, group)
	{
		ContextExpressionRoot = root;
	}
}
