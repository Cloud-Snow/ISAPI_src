using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TaxonomyItem", ServerTypeId = "{5f6011b8-fae0-4784-8882-85765261d951}")]
public class TaxonomyItem : ClientObject
{
	[Remote]
	public DateTime CreatedDate
	{
		get
		{
			CheckUninitializedProperty("CreatedDate");
			return (DateTime)base.ObjectData.Properties["CreatedDate"];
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
	public DateTime LastModifiedDate
	{
		get
		{
			CheckUninitializedProperty("LastModifiedDate");
			return (DateTime)base.ObjectData.Properties["LastModifiedDate"];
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
	public TermStore TermStore
	{
		get
		{
			TermStore termStore;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TermStore", out var value))
			{
				termStore = (TermStore)value;
			}
			else
			{
				termStore = new TermStore(base.Context, new ObjectPathProperty(base.Context, base.Path, "TermStore"));
				base.ObjectData.ClientObjectProperties["TermStore"] = termStore;
			}
			return termStore;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaxonomyItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CreatedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreatedDate"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "LastModifiedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastModifiedDate"] = reader.ReadDateTime();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "TermStore":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TermStore", TermStore, reader);
			TermStore.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public virtual void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<string> NormalizeName(ClientRuntimeContext context, string name)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{5f6011b8-fae0-4784-8882-85765261d951}", "NormalizeName", new object[1] { name });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
