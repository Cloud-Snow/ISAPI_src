using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of resources in a published project.</summary>
[ScriptType("PS.PublishedProjectResourceCollection", ServerTypeId = "{1202eb4a-efed-43bc-a5dd-ddaf11276f7a}")]
public class PublishedProjectResourceCollection : ClientObjectCollection<PublishedProjectResource>
{
	/// <summary>Creates an instance of the PublishedProjectResourceCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedProjectResourceCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the resource that is specified by the <see cref="P:Microsoft.ProjectServer.Client.ProjectResource.Id" /> value.</summary>
	/// <returns>The resource in the published project.</returns>
	/// <param name="objectId">The string representation of the resource GUID.</param>
	[Remote]
	public PublishedProjectResource GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PublishedProjectResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PublishedProjectResource>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PublishedProjectResource>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PublishedProjectResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PublishedProjectResource(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PublishedProjectResource GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PublishedProjectResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PublishedProjectResource>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PublishedProjectResource>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PublishedProjectResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PublishedProjectResource(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
