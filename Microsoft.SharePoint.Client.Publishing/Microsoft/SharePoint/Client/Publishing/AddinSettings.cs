using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.AddinSettings", ServerTypeId = "{7bc23bc0-cb63-4523-b967-a910c8b43668}")]
public sealed class AddinSettings : ClientObject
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
	public bool Enabled
	{
		get
		{
			CheckUninitializedProperty("Enabled");
			return (bool)base.ObjectData.Properties["Enabled"];
		}
		set
		{
			base.ObjectData.Properties["Enabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Enabled", value));
			}
		}
	}

	[Remote]
	public string HeadScript
	{
		get
		{
			CheckUninitializedProperty("HeadScript");
			return (string)base.ObjectData.Properties["HeadScript"];
		}
		set
		{
			base.ObjectData.Properties["HeadScript"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HeadScript", value));
			}
		}
	}

	[Remote]
	public string HtmlEndBody
	{
		get
		{
			CheckUninitializedProperty("HtmlEndBody");
			return (string)base.ObjectData.Properties["HtmlEndBody"];
		}
		set
		{
			base.ObjectData.Properties["HtmlEndBody"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HtmlEndBody", value));
			}
		}
	}

	[Remote]
	public string HtmlStartBody
	{
		get
		{
			CheckUninitializedProperty("HtmlStartBody");
			return (string)base.ObjectData.Properties["HtmlStartBody"];
		}
		set
		{
			base.ObjectData.Properties["HtmlStartBody"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HtmlStartBody", value));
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
	public IDictionary<string, string> MetaTagPagePropertyMappings
	{
		get
		{
			CheckUninitializedProperty("MetaTagPagePropertyMappings");
			return (IDictionary<string, string>)base.ObjectData.Properties["MetaTagPagePropertyMappings"];
		}
		set
		{
			base.ObjectData.Properties["MetaTagPagePropertyMappings"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MetaTagPagePropertyMappings", value));
			}
		}
	}

	[Remote]
	public string Namespace
	{
		get
		{
			CheckUninitializedProperty("Namespace");
			return (string)base.ObjectData.Properties["Namespace"];
		}
		set
		{
			base.ObjectData.Properties["Namespace"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Namespace", value));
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

	public AddinSettings(ClientRuntimeContext context, Guid id)
		: this(context, new ObjectPathConstructor(context, "{7bc23bc0-cb63-4523-b967-a910c8b43668}", new object[1] { id }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AddinSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Enabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Enabled"] = reader.ReadBoolean();
			break;
		case "HeadScript":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HeadScript"] = reader.ReadString();
			break;
		case "HtmlEndBody":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HtmlEndBody"] = reader.ReadString();
			break;
		case "HtmlStartBody":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HtmlStartBody"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "MetaTagPagePropertyMappings":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MetaTagPagePropertyMappings"] = reader.ReadDictionary<string>();
			break;
		case "Namespace":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Namespace"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
