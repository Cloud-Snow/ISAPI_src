using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.NavigationNode", ServerTypeId = "{cd5d6053-7ffd-41ac-bf36-7b856320a122}")]
public sealed class NavigationNode : ClientObject
{
	[Remote]
	public NavigationNodeCollection Children
	{
		get
		{
			NavigationNodeCollection navigationNodeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Children", out var value))
			{
				navigationNodeCollection = (NavigationNodeCollection)value;
			}
			else
			{
				navigationNodeCollection = new NavigationNodeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Children"));
				base.ObjectData.ClientObjectProperties["Children"] = navigationNodeCollection;
			}
			return navigationNodeCollection;
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsDocLib
	{
		get
		{
			CheckUninitializedProperty("IsDocLib");
			return (bool)base.ObjectData.Properties["IsDocLib"];
		}
	}

	[Remote]
	public bool IsExternal
	{
		get
		{
			CheckUninitializedProperty("IsExternal");
			return (bool)base.ObjectData.Properties["IsExternal"];
		}
	}

	[Remote]
	public bool IsVisible
	{
		get
		{
			CheckUninitializedProperty("IsVisible");
			return (bool)base.ObjectData.Properties["IsVisible"];
		}
		set
		{
			base.ObjectData.Properties["IsVisible"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsVisible", value));
			}
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 256)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["Title"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Title", value));
			}
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			CheckUninitializedProperty("Url");
			return (string)base.ObjectData.Properties["Url"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value != null && !Uri.TryCreate(value, UriKind.RelativeOrAbsolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("value");
			}
			base.ObjectData.Properties["Url"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Url", value));
			}
		}
	}

	internal void InitFromCreationInformation(NavigationNodeCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["Title"] = creation.Title;
			base.ObjectData.Properties["Url"] = creation.Url;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationNode(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Children":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Children", Children, reader);
			Children.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "IsDocLib":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDocLib"] = reader.ReadBoolean();
			break;
		case "IsExternal":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsExternal"] = reader.ReadBoolean();
			break;
		case "IsVisible":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsVisible"] = reader.ReadBoolean();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Url"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
		RefreshLoad();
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
