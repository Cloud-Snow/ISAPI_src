using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class ContextExpressionDTO : CommonDTOMembers
{
	[DataMember]
	public long ContextId;

	[DataMember]
	public ExpressionTypes ExpressionType;

	[DataMember]
	public ContextExpressionDTO Parent;

	[DataMember]
	public string Value;

	public ContextExpressionDTO(ContextExpression c)
		: base(c.Name, null, c.Id, c.LastChanged, null)
	{
		ExpressionType = c.Type;
		ContextId = ((c.Context == null) ? (-1) : c.Context.Id);
		if (c is KeyValueAtomicContextExpression)
		{
			Value = ((KeyValueAtomicContextExpression)c).Value;
		}
		Parent = ((c.Parent != null) ? new ContextExpressionDTO(c.Parent) : null);
	}

	public ContextExpressionDTO(long contextid, long id, string name, string value, byte type, DateTime change, SearchSettingGroupDTO group)
		: base(name, null, id, change, group)
	{
		ExpressionType = (ExpressionTypes)type;
		Value = value;
		ContextId = contextid;
	}
}
