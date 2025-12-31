using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of draft task link <see cref="T:Microsoft.ProjectServer.Client.DraftTaskLink" /> objects.</summary>
[ScriptType("PS.DraftTaskLinkCollection", ServerTypeId = "{96b053e0-4980-42b1-8cb2-4effee328783}")]
public class DraftTaskLinkCollection : ClientObjectCollection<DraftTaskLink>
{
	/// <summary>Creates an instance of the DraftTaskLinkCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftTaskLinkCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the draft task link that is specified by the <see cref="P:Microsoft.ProjectServer.Client.TaskLink.Id" /> value.</summary>
	/// <returns>The draft task link.</returns>
	/// <param name="objectId">The string representation of the task link GUID.</param>
	[Remote]
	public DraftTaskLink GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, DraftTaskLink> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, DraftTaskLink>)value;
		}
		else
		{
			dictionary = new Dictionary<string, DraftTaskLink>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		DraftTaskLink value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new DraftTaskLink(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public DraftTaskLink GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, DraftTaskLink> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, DraftTaskLink>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, DraftTaskLink>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		DraftTaskLink value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new DraftTaskLink(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the draft task link that is specified by the <see cref="T:Microsoft.ProjectServer.Client.TaskLinkCreationInformation" /> object to the collection.</summary>
	/// <returns>The draft task link.</returns>
	/// <param name="parameters">The properties of the draft task link to create.</param>
	[Remote]
	public DraftTaskLink Add(TaskLinkCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		DraftTaskLink draftTaskLink = new DraftTaskLink(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		draftTaskLink.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftTaskLink.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftTaskLink);
		context.AddQuery(objectIdentityQuery);
		AddChild(draftTaskLink);
		return draftTaskLink;
	}

	/// <summary>Removes the specified draft task link from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="TaskLink">The draft task link to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(DraftTaskLink TaskLink)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { TaskLink });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(TaskLink);
		return clientResult;
	}
}
