using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowDefinition", ServerTypeId = "{60320d36-4b4d-4bac-a092-8f8b5610edcd}")]
public sealed class WorkflowDefinition : ClientObject
{
	[Remote]
	public string AssociationUrl
	{
		get
		{
			CheckUninitializedProperty("AssociationUrl");
			return (string)base.ObjectData.Properties["AssociationUrl"];
		}
		set
		{
			base.ObjectData.Properties["AssociationUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssociationUrl", value));
			}
		}
	}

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
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
		set
		{
			base.ObjectData.Properties["DisplayName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayName", value));
			}
		}
	}

	[Remote]
	public string DraftVersion
	{
		get
		{
			CheckUninitializedProperty("DraftVersion");
			return (string)base.ObjectData.Properties["DraftVersion"];
		}
		set
		{
			base.ObjectData.Properties["DraftVersion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DraftVersion", value));
			}
		}
	}

	[Remote]
	public string FormField
	{
		get
		{
			CheckUninitializedProperty("FormField");
			return (string)base.ObjectData.Properties["FormField"];
		}
		set
		{
			base.ObjectData.Properties["FormField"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FormField", value));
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
		set
		{
			base.ObjectData.Properties["Id"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Id", value));
			}
		}
	}

	[Remote]
	public string InitiationUrl
	{
		get
		{
			CheckUninitializedProperty("InitiationUrl");
			return (string)base.ObjectData.Properties["InitiationUrl"];
		}
		set
		{
			base.ObjectData.Properties["InitiationUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "InitiationUrl", value));
			}
		}
	}

	[Remote]
	public IDictionary<string, string> Properties
	{
		get
		{
			CheckUninitializedProperty("Properties");
			return (IDictionary<string, string>)base.ObjectData.Properties["Properties"];
		}
	}

	[Remote]
	public bool Published
	{
		get
		{
			CheckUninitializedProperty("Published");
			return (bool)base.ObjectData.Properties["Published"];
		}
	}

	[Remote]
	public bool RequiresAssociationForm
	{
		get
		{
			CheckUninitializedProperty("RequiresAssociationForm");
			return (bool)base.ObjectData.Properties["RequiresAssociationForm"];
		}
		set
		{
			base.ObjectData.Properties["RequiresAssociationForm"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RequiresAssociationForm", value));
			}
		}
	}

	[Remote]
	public bool RequiresInitiationForm
	{
		get
		{
			CheckUninitializedProperty("RequiresInitiationForm");
			return (bool)base.ObjectData.Properties["RequiresInitiationForm"];
		}
		set
		{
			base.ObjectData.Properties["RequiresInitiationForm"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RequiresInitiationForm", value));
			}
		}
	}

	[Remote]
	public string RestrictToScope
	{
		get
		{
			CheckUninitializedProperty("RestrictToScope");
			return (string)base.ObjectData.Properties["RestrictToScope"];
		}
		set
		{
			base.ObjectData.Properties["RestrictToScope"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RestrictToScope", value));
			}
		}
	}

	[Remote]
	public string RestrictToType
	{
		get
		{
			CheckUninitializedProperty("RestrictToType");
			return (string)base.ObjectData.Properties["RestrictToType"];
		}
		set
		{
			base.ObjectData.Properties["RestrictToType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RestrictToType", value));
			}
		}
	}

	[Remote]
	public string Xaml
	{
		get
		{
			CheckUninitializedProperty("Xaml");
			return (string)base.ObjectData.Properties["Xaml"];
		}
		set
		{
			base.ObjectData.Properties["Xaml"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Xaml", value));
			}
		}
	}

	public WorkflowDefinition(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{60320d36-4b4d-4bac-a092-8f8b5610edcd}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDefinition(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AssociationUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AssociationUrl"] = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "DraftVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DraftVersion"] = reader.ReadString();
			break;
		case "FormField":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FormField"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "InitiationUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InitiationUrl"] = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Properties"] = reader.ReadDictionary<string>();
			break;
		case "Published":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Published"] = reader.ReadBoolean();
			break;
		case "RequiresAssociationForm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiresAssociationForm"] = reader.ReadBoolean();
			break;
		case "RequiresInitiationForm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiresInitiationForm"] = reader.ReadBoolean();
			break;
		case "RestrictToScope":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RestrictToScope"] = reader.ReadString();
			break;
		case "RestrictToType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RestrictToType"] = reader.ReadString();
			break;
		case "Xaml":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Xaml"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void SetProperty(string propertyName, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetProperty", new object[2] { propertyName, value });
		context.AddQuery(query);
	}
}
