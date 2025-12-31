using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EnterpriseProjectType", ServerTypeId = "{ad51dec6-6566-49ce-adea-04b9cf609aa8}")]
public class EnterpriseProjectType : ClientObject
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string ImageUrl
	{
		get
		{
			CheckUninitializedProperty("ImageUrl");
			return (string)base.ObjectData.Properties["ImageUrl"];
		}
		set
		{
			base.ObjectData.Properties["ImageUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ImageUrl", value));
			}
		}
	}

	[Remote]
	public bool IsDefault
	{
		get
		{
			CheckUninitializedProperty("IsDefault");
			return (bool)base.ObjectData.Properties["IsDefault"];
		}
		set
		{
			base.ObjectData.Properties["IsDefault"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsDefault", value));
			}
		}
	}

	[Remote]
	public bool IsManaged
	{
		get
		{
			CheckUninitializedProperty("IsManaged");
			return (bool)base.ObjectData.Properties["IsManaged"];
		}
		set
		{
			base.ObjectData.Properties["IsManaged"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsManaged", value));
			}
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	[Remote]
	public int Order
	{
		get
		{
			CheckUninitializedProperty("Order");
			return (int)base.ObjectData.Properties["Order"];
		}
		set
		{
			base.ObjectData.Properties["Order"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Order", value));
			}
		}
	}

	[Remote]
	public ProjectDetailPageCollection ProjectDetailPages
	{
		get
		{
			ProjectDetailPageCollection projectDetailPageCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectDetailPages", out var value))
			{
				projectDetailPageCollection = (ProjectDetailPageCollection)value;
			}
			else
			{
				projectDetailPageCollection = new ProjectDetailPageCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectDetailPages"));
				base.ObjectData.ClientObjectProperties["ProjectDetailPages"] = projectDetailPageCollection;
			}
			return projectDetailPageCollection;
		}
	}

	[Remote]
	public Guid ProjectPlanTemplateId
	{
		get
		{
			CheckUninitializedProperty("ProjectPlanTemplateId");
			return (Guid)base.ObjectData.Properties["ProjectPlanTemplateId"];
		}
		set
		{
			base.ObjectData.Properties["ProjectPlanTemplateId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProjectPlanTemplateId", value));
			}
		}
	}

	[Remote]
	public Guid WorkflowAssociationId
	{
		get
		{
			CheckUninitializedProperty("WorkflowAssociationId");
			return (Guid)base.ObjectData.Properties["WorkflowAssociationId"];
		}
		set
		{
			base.ObjectData.Properties["WorkflowAssociationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkflowAssociationId", value));
			}
		}
	}

	[Remote]
	public string WorkflowAssociationName
	{
		get
		{
			CheckUninitializedProperty("WorkflowAssociationName");
			return (string)base.ObjectData.Properties["WorkflowAssociationName"];
		}
		set
		{
			base.ObjectData.Properties["WorkflowAssociationName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkflowAssociationName", value));
			}
		}
	}

	[Remote]
	public string WorkspaceTemplateName
	{
		get
		{
			CheckUninitializedProperty("WorkspaceTemplateName");
			return (string)base.ObjectData.Properties["WorkspaceTemplateName"];
		}
		set
		{
			base.ObjectData.Properties["WorkspaceTemplateName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkspaceTemplateName", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EnterpriseProjectType(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageUrl"] = reader.ReadString();
			break;
		case "IsDefault":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDefault"] = reader.ReadBoolean();
			break;
		case "IsManaged":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsManaged"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Order":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Order"] = reader.ReadInt32();
			break;
		case "ProjectDetailPages":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectDetailPages", ProjectDetailPages, reader);
			ProjectDetailPages.FromJson(reader);
			break;
		case "ProjectPlanTemplateId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectPlanTemplateId"] = reader.ReadGuid();
			break;
		case "WorkflowAssociationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkflowAssociationId"] = reader.ReadGuid();
			break;
		case "WorkflowAssociationName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkflowAssociationName"] = reader.ReadString();
			break;
		case "WorkspaceTemplateName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkspaceTemplateName"] = reader.ReadString();
			break;
		}
		return flag;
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
