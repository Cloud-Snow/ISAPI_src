using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.CalloutInfo", ServerTypeId = "{b869cd40-9a6e-4c16-916f-c73ee85745cb}")]
public sealed class CalloutInfo : ClientObject
{
	[Remote]
	public string[] Contacts
	{
		get
		{
			CheckUninitializedProperty("Contacts");
			return (string[])base.ObjectData.Properties["Contacts"];
		}
		set
		{
			base.ObjectData.Properties["Contacts"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Contacts", value));
			}
		}
	}

	[Remote]
	public string DirectLinkTitle
	{
		get
		{
			CheckUninitializedProperty("DirectLinkTitle");
			return (string)base.ObjectData.Properties["DirectLinkTitle"];
		}
		set
		{
			base.ObjectData.Properties["DirectLinkTitle"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DirectLinkTitle", value));
			}
		}
	}

	[Remote]
	public string DirectLinkUrl
	{
		get
		{
			CheckUninitializedProperty("DirectLinkUrl");
			return (string)base.ObjectData.Properties["DirectLinkUrl"];
		}
		set
		{
			base.ObjectData.Properties["DirectLinkUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DirectLinkUrl", value));
			}
		}
	}

	[Remote]
	public string[] Hierarchy
	{
		get
		{
			CheckUninitializedProperty("Hierarchy");
			return (string[])base.ObjectData.Properties["Hierarchy"];
		}
		set
		{
			base.ObjectData.Properties["Hierarchy"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Hierarchy", value));
			}
		}
	}

	[Remote]
	public string[] Predecessors
	{
		get
		{
			CheckUninitializedProperty("Predecessors");
			return (string[])base.ObjectData.Properties["Predecessors"];
		}
		set
		{
			base.ObjectData.Properties["Predecessors"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Predecessors", value));
			}
		}
	}

	[Remote]
	public string[] Successors
	{
		get
		{
			CheckUninitializedProperty("Successors");
			return (string[])base.ObjectData.Properties["Successors"];
		}
		set
		{
			base.ObjectData.Properties["Successors"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Successors", value));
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
			base.ObjectData.Properties["Url"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Url", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CalloutInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Contacts":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Contacts"] = reader.ReadStringArray();
			break;
		case "DirectLinkTitle":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DirectLinkTitle"] = reader.ReadString();
			break;
		case "DirectLinkUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DirectLinkUrl"] = reader.ReadString();
			break;
		case "Hierarchy":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Hierarchy"] = reader.ReadStringArray();
			break;
		case "Predecessors":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Predecessors"] = reader.ReadStringArray();
			break;
		case "Successors":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Successors"] = reader.ReadStringArray();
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
}
