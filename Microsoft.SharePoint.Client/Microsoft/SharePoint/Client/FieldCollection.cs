using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldCollection", ServerTypeId = "{d449d756-e113-4d27-a5e7-609cbc3eba7e}")]
public class FieldCollection : ClientObjectCollection<Field>
{
	[Remote]
	public string SchemaXml
	{
		get
		{
			CheckUninitializedProperty("SchemaXml");
			return (string)base.ObjectData.Properties["SchemaXml"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Field GetByTitle(string title)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (title == null)
			{
				throw ClientUtility.CreateArgumentNullException("title");
			}
			if (title != null && title.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("title");
			}
		}
		Dictionary<string, Field> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByTitle", out var value))
		{
			dictionary = (Dictionary<string, Field>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Field>();
			base.ObjectData.MethodReturnObjects["GetByTitle"] = dictionary;
		}
		Field value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(title, out value2))
		{
			return value2;
		}
		value2 = new Field(context, new ObjectPathMethod(context, base.Path, "GetByTitle", new object[1] { title }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[title] = value2;
		}
		return value2;
	}

	[Remote]
	public Field GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Field> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, Field>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Field>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Field value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new Field(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		string text;
		if ((text = peekedName) != null && text == "SchemaXml")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SchemaXml"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public Field Add(Field field)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && field == null)
		{
			throw ClientUtility.CreateArgumentNullException("field");
		}
		Field field2 = new Field(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { field }));
		field2.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(field2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, field2);
		context.AddQuery(objectIdentityQuery);
		AddChild(field2);
		return field2;
	}

	[Remote]
	public Field AddDependentLookup(string displayName, Field primaryLookupField, string lookupField)
	{
		ClientRuntimeContext context = base.Context;
		Field field = new Field(context, new ObjectPathMethod(context, base.Path, "AddDependentLookup", new object[3] { displayName, primaryLookupField, lookupField }));
		field.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(field.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, field);
		context.AddQuery(objectIdentityQuery);
		AddChild(field);
		return field;
	}

	[Remote]
	public Field AddFieldAsXml(string schemaXml, bool addToDefaultView, AddFieldOptions options)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (schemaXml == null)
			{
				throw ClientUtility.CreateArgumentNullException("schemaXml");
			}
			if (schemaXml != null && schemaXml.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("schemaXml");
			}
		}
		Field field = new Field(context, new ObjectPathMethod(context, base.Path, "AddFieldAsXml", new object[3] { schemaXml, addToDefaultView, options }));
		field.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(field.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, field);
		context.AddQuery(objectIdentityQuery);
		AddChild(field);
		return field;
	}

	[Remote]
	public Field GetByInternalNameOrTitle(string strName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (strName == null)
			{
				throw ClientUtility.CreateArgumentNullException("strName");
			}
			if (strName != null && strName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("strName");
			}
		}
		Dictionary<string, Field> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByInternalNameOrTitle", out var value))
		{
			dictionary = (Dictionary<string, Field>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Field>();
			base.ObjectData.MethodReturnObjects["GetByInternalNameOrTitle"] = dictionary;
		}
		Field value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(strName, out value2))
		{
			return value2;
		}
		value2 = new Field(context, new ObjectPathMethod(context, base.Path, "GetByInternalNameOrTitle", new object[1] { strName }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[strName] = value2;
		}
		return value2;
	}
}
