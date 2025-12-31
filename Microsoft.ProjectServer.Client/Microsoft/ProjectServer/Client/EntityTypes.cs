using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EntityTypes", ServerTypeId = "{a5a44400-50a4-45cc-8d70-186019f739c1}")]
public class EntityTypes : ClientObject
{
	[Remote]
	public EntityType AssignmentEntity
	{
		get
		{
			EntityType entityType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AssignmentEntity", out var value))
			{
				entityType = (EntityType)value;
			}
			else
			{
				entityType = new EntityType(base.Context, new ObjectPathProperty(base.Context, base.Path, "AssignmentEntity"));
				base.ObjectData.ClientObjectProperties["AssignmentEntity"] = entityType;
			}
			return entityType;
		}
	}

	[Remote]
	public EntityType ProjectEntity
	{
		get
		{
			EntityType entityType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectEntity", out var value))
			{
				entityType = (EntityType)value;
			}
			else
			{
				entityType = new EntityType(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectEntity"));
				base.ObjectData.ClientObjectProperties["ProjectEntity"] = entityType;
			}
			return entityType;
		}
	}

	[Remote]
	public EntityType ResourceEntity
	{
		get
		{
			EntityType entityType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ResourceEntity", out var value))
			{
				entityType = (EntityType)value;
			}
			else
			{
				entityType = new EntityType(base.Context, new ObjectPathProperty(base.Context, base.Path, "ResourceEntity"));
				base.ObjectData.ClientObjectProperties["ResourceEntity"] = entityType;
			}
			return entityType;
		}
	}

	[Remote]
	public EntityType TaskEntity
	{
		get
		{
			EntityType entityType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TaskEntity", out var value))
			{
				entityType = (EntityType)value;
			}
			else
			{
				entityType = new EntityType(base.Context, new ObjectPathProperty(base.Context, base.Path, "TaskEntity"));
				base.ObjectData.ClientObjectProperties["TaskEntity"] = entityType;
			}
			return entityType;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EntityTypes(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AssignmentEntity":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AssignmentEntity", AssignmentEntity, reader);
			AssignmentEntity.FromJson(reader);
			break;
		case "ProjectEntity":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectEntity", ProjectEntity, reader);
			ProjectEntity.FromJson(reader);
			break;
		case "ResourceEntity":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ResourceEntity", ResourceEntity, reader);
			ResourceEntity.FromJson(reader);
			break;
		case "TaskEntity":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TaskEntity", TaskEntity, reader);
			TaskEntity.FromJson(reader);
			break;
		}
		return flag;
	}
}
