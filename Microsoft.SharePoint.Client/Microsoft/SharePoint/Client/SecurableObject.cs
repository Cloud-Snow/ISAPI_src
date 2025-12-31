using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SecurableObject", ServerTypeId = "{1b1bf348-994e-44fd-823f-0748f5ad94c8}")]
public class SecurableObject : ClientObject
{
	[Remote]
	public SecurableObject FirstUniqueAncestorSecurableObject
	{
		get
		{
			SecurableObject securableObject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FirstUniqueAncestorSecurableObject", out var value))
			{
				securableObject = (SecurableObject)value;
			}
			else
			{
				securableObject = new SecurableObject(base.Context, new ObjectPathProperty(base.Context, base.Path, "FirstUniqueAncestorSecurableObject"));
				base.ObjectData.ClientObjectProperties["FirstUniqueAncestorSecurableObject"] = securableObject;
			}
			return securableObject;
		}
	}

	[Remote]
	public bool HasUniqueRoleAssignments
	{
		get
		{
			CheckUninitializedProperty("HasUniqueRoleAssignments");
			return (bool)base.ObjectData.Properties["HasUniqueRoleAssignments"];
		}
	}

	[Remote]
	public RoleAssignmentCollection RoleAssignments
	{
		get
		{
			RoleAssignmentCollection roleAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RoleAssignments", out var value))
			{
				roleAssignmentCollection = (RoleAssignmentCollection)value;
			}
			else
			{
				roleAssignmentCollection = new RoleAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RoleAssignments"));
				base.ObjectData.ClientObjectProperties["RoleAssignments"] = roleAssignmentCollection;
			}
			return roleAssignmentCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SecurableObject(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FirstUniqueAncestorSecurableObject":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FirstUniqueAncestorSecurableObject", FirstUniqueAncestorSecurableObject, reader);
			FirstUniqueAncestorSecurableObject.FromJson(reader);
			break;
		case "HasUniqueRoleAssignments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasUniqueRoleAssignments"] = reader.ReadBoolean();
			break;
		case "RoleAssignments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RoleAssignments", RoleAssignments, reader);
			RoleAssignments.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public virtual void ResetRoleInheritance()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ResetRoleInheritance", null);
		context.AddQuery(query);
	}

	[Remote]
	public virtual void BreakRoleInheritance(bool copyRoleAssignments, bool clearSubscopes)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "BreakRoleInheritance", new object[2] { copyRoleAssignments, clearSubscopes });
		context.AddQuery(query);
	}
}
