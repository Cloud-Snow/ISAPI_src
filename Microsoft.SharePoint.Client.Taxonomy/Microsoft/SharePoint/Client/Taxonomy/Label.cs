using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.Label", ServerTypeId = "{81503ae1-8747-4684-a172-163c7e009ef9}")]
public sealed class Label : ClientObject
{
	[Remote]
	public bool IsDefaultForLanguage
	{
		get
		{
			CheckUninitializedProperty("IsDefaultForLanguage");
			return (bool)base.ObjectData.Properties["IsDefaultForLanguage"];
		}
	}

	[Remote]
	public int Language
	{
		get
		{
			CheckUninitializedProperty("Language");
			return (int)base.ObjectData.Properties["Language"];
		}
		set
		{
			base.ObjectData.Properties["Language"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Language", value));
			}
		}
	}

	[Remote]
	public Term Term
	{
		get
		{
			Term term;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Term", out var value))
			{
				term = (Term)value;
			}
			else
			{
				term = new Term(base.Context, new ObjectPathProperty(base.Context, base.Path, "Term"));
				base.ObjectData.ClientObjectProperties["Term"] = term;
			}
			return term;
		}
	}

	[Remote]
	public string Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (string)base.ObjectData.Properties["Value"];
		}
		set
		{
			base.ObjectData.Properties["Value"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Value", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Label(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsDefaultForLanguage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDefaultForLanguage"] = reader.ReadBoolean();
			break;
		case "Language":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Language"] = reader.ReadInt32();
			break;
		case "Term":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Term", Term, reader);
			Term.FromJson(reader);
			break;
		case "Value":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Value"] = reader.ReadString();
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
	}

	[Remote]
	public void SetAsDefaultForLanguage()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetAsDefaultForLanguage", null);
		context.AddQuery(query);
	}
}
