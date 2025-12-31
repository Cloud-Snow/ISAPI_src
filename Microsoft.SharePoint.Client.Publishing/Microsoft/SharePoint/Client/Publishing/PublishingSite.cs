using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.PublishingSite", ServerTypeId = "{8a896237-0d29-4a38-a399-c8fde4b09d80}")]
public sealed class PublishingSite : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishingSite(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static void CreatePageLayout(ClientRuntimeContext context, PageLayoutCreationInformation parameters)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{8a896237-0d29-4a38-a399-c8fde4b09d80}", "CreatePageLayout", new object[1] { parameters });
		context.AddQuery(query);
	}
}
