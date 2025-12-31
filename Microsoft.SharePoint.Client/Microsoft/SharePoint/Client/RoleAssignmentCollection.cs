using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RoleAssignmentCollection", ServerTypeId = "{2690207a-e174-4d49-b2ca-cff663225dc1}")]
public sealed class RoleAssignmentCollection : ClientObjectCollection<RoleAssignment>
{
	[Remote]
	public GroupCollection Groups
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Groups", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Groups"));
				base.ObjectData.ClientObjectProperties["Groups"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RoleAssignmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		string text;
		if ((text = peekedName) != null && text == "Groups")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Groups", Groups, reader);
			Groups.FromJson(reader);
		}
		return flag;
	}

	[Remote]
	public RoleAssignment GetByPrincipal(Principal principalToFind)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && principalToFind == null)
		{
			throw ClientUtility.CreateArgumentNullException("principalToFind");
		}
		RoleAssignment roleAssignment = new RoleAssignment(context, new ObjectPathMethod(context, base.Path, "GetByPrincipal", new object[1] { principalToFind }));
		roleAssignment.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(roleAssignment.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, roleAssignment);
		context.AddQuery(objectIdentityQuery);
		return roleAssignment;
	}

	[Remote]
	public RoleAssignment GetByPrincipalId(int principalId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, RoleAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByPrincipalId", out var value))
		{
			dictionary = (Dictionary<int, RoleAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<int, RoleAssignment>();
			base.ObjectData.MethodReturnObjects["GetByPrincipalId"] = dictionary;
		}
		RoleAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(principalId, out value2))
		{
			return value2;
		}
		value2 = new RoleAssignment(context, new ObjectPathMethod(context, base.Path, "GetByPrincipalId", new object[1] { principalId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[principalId] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public RoleAssignment Add(Principal principal, RoleDefinitionBindingCollection roleBindings)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (principal == null)
			{
				throw ClientUtility.CreateArgumentNullException("principal");
			}
			if (roleBindings == null)
			{
				throw ClientUtility.CreateArgumentNullException("roleBindings");
			}
		}
		RoleAssignment roleAssignment = new RoleAssignment(context, new ObjectPathMethod(context, base.Path, "Add", new object[2] { principal, roleBindings }));
		roleAssignment.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(roleAssignment.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, roleAssignment);
		context.AddQuery(objectIdentityQuery);
		AddChild(roleAssignment);
		return roleAssignment;
	}
}
