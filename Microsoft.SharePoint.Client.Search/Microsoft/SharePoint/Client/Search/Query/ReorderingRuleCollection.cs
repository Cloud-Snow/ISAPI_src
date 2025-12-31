using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.ReorderingRuleCollection", ServerTypeId = "{b0522938-e1b7-4fc4-a6a8-bd3ed873e614}")]
public sealed class ReorderingRuleCollection : ClientObjectCollection<ReorderingRule>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ReorderingRuleCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(ReorderingRuleMatchType matchType, string matchValue, int boost)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[3] { matchType, matchValue, boost });
		context.AddQuery(query);
	}

	[Remote]
	public void Clear()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Clear", null);
		context.AddQuery(query);
	}
}
