using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.EnterpriseResource" /> objects.</summary>
[ScriptType("PS.EnterpriseResourceCollection", ServerTypeId = "{4906f478-38f2-405a-aeb9-3533866f500d}")]
public class EnterpriseResourceCollection : ClientObjectCollection<EnterpriseResource>
{
	/// <summary>Creates an instance of the EnterpriseResourceCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public EnterpriseResourceCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the enterprise resource that is specified by the <see cref="P:Microsoft.ProjectServer.Client.EnterpriseResource.Name" /> value.</summary>
	/// <returns>The enterprise resource.</returns>
	/// <param name="objectId">The string representation of the enterprise resource GUID.</param>
	[Remote]
	public EnterpriseResource GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, EnterpriseResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, EnterpriseResource>)value;
		}
		else
		{
			dictionary = new Dictionary<string, EnterpriseResource>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		EnterpriseResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new EnterpriseResource(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public EnterpriseResource GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, EnterpriseResource> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, EnterpriseResource>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, EnterpriseResource>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		EnterpriseResource value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new EnterpriseResource(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public EnterpriseResource GetByUser(User user)
	{
		ClientRuntimeContext context = base.Context;
		return new EnterpriseResource(context, new ObjectPathMethod(context, base.Path, "GetByUser", new object[1] { user }));
	}

	/// <summary>Adds the enterprise resource that is specified by the <see cref="T:Microsoft.ProjectServer.Client.AssignmentCreationInformation" /> object to the collection.</summary>
	/// <returns>The enterprise resource.</returns>
	[Remote]
	public EnterpriseResource Add(EnterpriseResourceCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		EnterpriseResource enterpriseResource = new EnterpriseResource(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		enterpriseResource.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(enterpriseResource.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, enterpriseResource);
		context.AddQuery(objectIdentityQuery);
		AddChild(enterpriseResource);
		return enterpriseResource;
	}

	/// <summary>Removes the specified enterprise resource from a project.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="resource">The enterprise resource to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(EnterpriseResource resource)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { resource });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(resource);
		return clientResult;
	}

	/// <summary>Updates the enterprise resource collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}
