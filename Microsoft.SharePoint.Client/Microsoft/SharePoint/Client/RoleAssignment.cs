using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RoleAssignment", ServerTypeId = "{07da03be-4d19-48f3-9c5f-7c67b134a93b}")]
public sealed class RoleAssignment : ClientObject
{
	[Remote]
	public Principal Member
	{
		get
		{
			Principal principal;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Member", out var value))
			{
				principal = (Principal)value;
			}
			else
			{
				principal = new Principal(base.Context, new ObjectPathProperty(base.Context, base.Path, "Member"));
				base.ObjectData.ClientObjectProperties["Member"] = principal;
			}
			return principal;
		}
	}

	[Remote]
	public int PrincipalId
	{
		get
		{
			CheckUninitializedProperty("PrincipalId");
			return (int)base.ObjectData.Properties["PrincipalId"];
		}
	}

	[Remote]
	public RoleDefinitionBindingCollection RoleDefinitionBindings
	{
		get
		{
			RoleDefinitionBindingCollection roleDefinitionBindingCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RoleDefinitionBindings", out var value))
			{
				roleDefinitionBindingCollection = (RoleDefinitionBindingCollection)value;
			}
			else
			{
				roleDefinitionBindingCollection = new RoleDefinitionBindingCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RoleDefinitionBindings"));
				base.ObjectData.ClientObjectProperties["RoleDefinitionBindings"] = roleDefinitionBindingCollection;
			}
			return roleDefinitionBindingCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RoleAssignment(ClientRuntimeContext context, ObjectPath objectPath)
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
		switch (peekedName)
		{
		case "Member":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Member", Member, reader);
			Member.FromJson(reader);
			break;
		case "PrincipalId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalId"] = reader.ReadInt32();
			break;
		case "RoleDefinitionBindings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RoleDefinitionBindings", RoleDefinitionBindings, reader);
			RoleDefinitionBindings.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void ImportRoleDefinitionBindings(RoleDefinitionBindingCollection roleDefinitionBindings)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ImportRoleDefinitionBindings", new object[1] { roleDefinitionBindings });
		context.AddQuery(query);
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
