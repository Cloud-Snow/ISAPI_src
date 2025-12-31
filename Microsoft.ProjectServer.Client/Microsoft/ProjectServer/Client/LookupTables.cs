using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupTables", ServerTypeId = "{17d4153d-a3d7-4c5e-9282-23e76d25197d}")]
public class LookupTables : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupTables(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static ClientArrayResult<char> InvalidNameCharacters(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{17d4153d-a3d7-4c5e-9282-23e76d25197d}", "InvalidNameCharacters", null);
		context.AddQuery(clientAction);
		ClientArrayResult<char> clientArrayResult = new ClientArrayResult<char>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}
