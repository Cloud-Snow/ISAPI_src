using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Publishing.Navigation;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.PublishingPage", ServerTypeId = "{e361280d-01dc-431a-9823-4afacd06418b}")]
public sealed class PublishingPage : ScheduledItem
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishingPage(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<string> AddFriendlyUrl(string friendlyUrlSegment, NavigationTermSetItem editableParent, bool doAddToNavigation)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AddFriendlyUrl", new object[3] { friendlyUrlSegment, editableParent, doAddToNavigation });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static PublishingPage GetPublishingPage(ClientRuntimeContext context, ListItem sourceListItem)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new PublishingPage(context, new ObjectPathStaticMethod(context, "{e361280d-01dc-431a-9823-4afacd06418b}", "GetPublishingPage", new object[1] { sourceListItem }));
	}
}
