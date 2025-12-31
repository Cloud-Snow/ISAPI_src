using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.NavigationNodeCollection", ServerTypeId = "{2d818ed7-8fef-4a1c-bceb-a9404dfa482f}")]
public sealed class NavigationNodeCollection : ClientObjectCollection<NavigationNode>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationNodeCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public NavigationNode Add(NavigationNodeCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (parameters == null)
			{
				throw ClientUtility.CreateArgumentNullException("parameters");
			}
			if (parameters != null && parameters.Title != null && parameters.Title.Length > 256)
			{
				throw ClientUtility.CreateArgumentException("parameters.Title");
			}
		}
		NavigationNode navigationNode = new NavigationNode(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		navigationNode.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationNode.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationNode);
		context.AddQuery(objectIdentityQuery);
		AddChild(navigationNode);
		navigationNode.InitFromCreationInformation(parameters);
		return navigationNode;
	}
}
