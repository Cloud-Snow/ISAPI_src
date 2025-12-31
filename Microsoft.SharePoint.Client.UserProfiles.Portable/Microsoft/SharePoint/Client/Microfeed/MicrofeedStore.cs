using System;
using System.ComponentModel;
using System.IO;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedStore", ServerTypeId = "{161dc7a0-cfdf-413d-b2d4-f046a70f96e6}")]
public class MicrofeedStore : ClientObject
{
	public MicrofeedStore(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{161dc7a0-cfdf-413d-b2d4-f046a70f96e6}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedStore(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static SocialFeedManager GetSocialFeedManagerForUser(ClientRuntimeContext context, string accountName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new SocialFeedManager(context, new ObjectPathStaticMethod(context, "{161dc7a0-cfdf-413d-b2d4-f046a70f96e6}", "GetSocialFeedManagerForUser", new object[1] { accountName }));
	}

	[Remote]
	public void AddData(string name, byte[] data)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddData", new object[2] { name, data });
		context.AddQuery(query);
	}

	[Remote]
	public void AddDataAsStream(string name, Stream data)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddDataAsStream", new object[2] { name, data });
		context.AddQuery(query);
	}

	[Remote]
	public MicrofeedData GetItem(string storeIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		return new MicrofeedData(context, new ObjectPathMethod(context, base.Path, "GetItem", new object[1] { storeIdentifier }));
	}

	[Remote]
	public MicrofeedData NewItem(string storeIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		return new MicrofeedData(context, new ObjectPathMethod(context, base.Path, "NewItem", new object[1] { storeIdentifier }));
	}

	[Remote]
	public MicrofeedDataCollection Query(string storeIdentifier, MicrofeedDataQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new MicrofeedDataCollection(context, new ObjectPathMethod(context, base.Path, "Query", new object[2] { storeIdentifier, query }));
	}

	[Remote]
	public void ExecutePendingOperations()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ExecutePendingOperations", null);
		context.AddQuery(query);
	}

	[Remote]
	public void IncrementUnreadAtMentionCount(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "IncrementUnreadAtMentionCount", new object[1] { accountName });
		context.AddQuery(query);
	}

	[Remote]
	public void SetPostLikeStatus(string accountName, string postId, bool like)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetPostLikeStatus", new object[3] { accountName, postId, like });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> GetSocialProperties(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetSocialProperties", new object[1] { accountName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
