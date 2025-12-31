using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.DraftProjectResource" /> objects.</summary>
[ScriptType("PS.DraftProjectResourceCollection", ServerTypeId = "{21317bd3-c5fc-431d-8283-f4ac2c508c63}")]
public class DraftProjectResourceCollection : ClientObjectCollection<DraftProjectResource>
{
	/// <summary>Creates an instance of the DraftProjectResourceCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftProjectResourceCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the draft project resource that is specified by the <see cref="P:Microsoft.ProjectServer.Client.ProjectResource.Id" /> value.</summary>
	/// <returns>The draft project resource.</returns>
	/// <param name="objectId">The string representation of the project resource GUID.</param>
	[Remote]
	public DraftProjectResource GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, DraftProjectResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, DraftProjectResource>)value;
		}
		else
		{
			dictionary = new Dictionary<string, DraftProjectResource>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		DraftProjectResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new DraftProjectResource(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public DraftProjectResource GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, DraftProjectResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, DraftProjectResource>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, DraftProjectResource>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		DraftProjectResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new DraftProjectResource(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds a new project resource that is specified by the <see cref="T:Microsoft.ProjectServer.Client.ProjectResourceCreationInformation" /> object to the collection.</summary>
	/// <returns>The draft project resource.</returns>
	/// <param name="parameters">The properties of the project resource to create.</param>
	[Remote]
	public DraftProjectResource Add(ProjectResourceCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		DraftProjectResource draftProjectResource = new DraftProjectResource(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		draftProjectResource.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftProjectResource.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftProjectResource);
		context.AddQuery(objectIdentityQuery);
		AddChild(draftProjectResource);
		return draftProjectResource;
	}

	/// <summary>Adds an existing enterprise resource to the draft project resource collection.</summary>
	/// <returns>The draft project resource.</returns>
	/// <param name="resource">The enterprise resource to add.</param>
	[Remote]
	public DraftProjectResource AddEnterpriseResource(EnterpriseResource resource)
	{
		ClientRuntimeContext context = base.Context;
		DraftProjectResource draftProjectResource = new DraftProjectResource(context, new ObjectPathMethod(context, base.Path, "AddEnterpriseResource", new object[1] { resource }));
		draftProjectResource.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftProjectResource.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftProjectResource);
		context.AddQuery(objectIdentityQuery);
		AddChild(draftProjectResource);
		return draftProjectResource;
	}

	/// <summary>Removes the specified draft project resource from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="resource">The draft project resource to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(DraftProjectResource resource)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { resource });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(resource);
		return clientResult;
	}
}
