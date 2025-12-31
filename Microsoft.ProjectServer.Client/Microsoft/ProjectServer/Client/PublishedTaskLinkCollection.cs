using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of task links in a published project.</summary>
[ScriptType("PS.PublishedTaskLinkCollection", ServerTypeId = "{14241a07-7175-4653-9862-d87ba410419c}")]
public class PublishedTaskLinkCollection : ClientObjectCollection<PublishedTaskLink>
{
	/// <summary>Creates an instance of the PublishedTaskLinkCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedTaskLinkCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the task link that is specified by the <see cref="P:Microsoft.ProjectServer.Client.TaskLink.Id" /> value.</summary>
	/// <returns>The task link in the published project.</returns>
	/// <param name="objectId">The string representation of the task link GUID.</param>
	[Remote]
	public PublishedTaskLink GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PublishedTaskLink> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PublishedTaskLink>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PublishedTaskLink>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PublishedTaskLink value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PublishedTaskLink(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PublishedTaskLink GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PublishedTaskLink> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PublishedTaskLink>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PublishedTaskLink>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PublishedTaskLink value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PublishedTaskLink(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
