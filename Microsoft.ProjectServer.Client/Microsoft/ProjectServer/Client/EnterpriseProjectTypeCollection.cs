using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.EnterpriseProjectType" /> (EPT) objects.</summary>
[ScriptType("PS.EnterpriseProjectTypeCollection", ServerTypeId = "{cbea79d3-a220-4cdd-acf3-fa6b23c04f4f}")]
public class EnterpriseProjectTypeCollection : ClientObjectCollection<EnterpriseProjectType>
{
	/// <summary>Creates an instance of the EnterpriseProjectTypeCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public EnterpriseProjectTypeCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the enterprise project type (EPT) that is specified by the <see cref="P:Microsoft.ProjectServer.Client.EnterpriseProjectType.Id" /> value.</summary>
	/// <returns>The EPT.</returns>
	/// <param name="objectId">The string representation of the EPT GUID.</param>
	[Remote]
	public EnterpriseProjectType GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, EnterpriseProjectType> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, EnterpriseProjectType>)value;
		}
		else
		{
			dictionary = new Dictionary<string, EnterpriseProjectType>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		EnterpriseProjectType value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new EnterpriseProjectType(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public EnterpriseProjectType GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, EnterpriseProjectType> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, EnterpriseProjectType>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, EnterpriseProjectType>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		EnterpriseProjectType value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new EnterpriseProjectType(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Updates the enterprise project type (EPT) collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public EnterpriseProjectType Add(EnterpriseProjectTypeCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		EnterpriseProjectType enterpriseProjectType = new EnterpriseProjectType(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		enterpriseProjectType.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(enterpriseProjectType.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, enterpriseProjectType);
		context.AddQuery(objectIdentityQuery);
		AddChild(enterpriseProjectType);
		return enterpriseProjectType;
	}

	/// <summary>Removes the specified enterprise project type (EPT) from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="ept">The EPT to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(EnterpriseProjectType ept)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { ept });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(ept);
		return clientResult;
	}
}
