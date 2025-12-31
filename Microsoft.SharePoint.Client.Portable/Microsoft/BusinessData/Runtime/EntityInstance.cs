using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Runtime;

[ScriptType("SP.BusinessData.Runtime.EntityInstance", ServerTypeId = "{c75b5d2d-1e0c-41e2-89d1-a3b6016ac9ce}")]
public class EntityInstance : ClientObject
{
	public Dictionary<string, object> FieldValues
	{
		get
		{
			Dictionary<string, object> dictionary = null;
			object value = null;
			if (base.ObjectData.MethodReturnObjects.TryGetValue("$m_dict", out value))
			{
				dictionary = value as Dictionary<string, object>;
			}
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, object>();
				base.ObjectData.MethodReturnObjects["$m_dict"] = dictionary;
			}
			return dictionary;
		}
	}

	public object this[string fieldName]
	{
		[PseudoRemote(Name = "GetFieldValue")]
		get
		{
			return GetFieldValue(fieldName);
		}
		[Remote(Name = "SetFieldValue")]
		set
		{
			SetFieldValue(fieldName, value);
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EntityInstance(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
	}

	[PseudoRemote]
	internal object GetFieldValue(string fieldName)
	{
		object value = null;
		if (FieldValues.TryGetValue(fieldName, out value))
		{
			return value;
		}
		throw new PropertyOrFieldNotInitializedException();
	}

	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}

	[Remote]
	internal void SetFieldValue(string fieldDotNotation, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldDotNotation] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValue", new object[2] { fieldDotNotation, value });
		context?.AddQuery(query);
	}

	[Remote]
	public void CreateInstance(string fieldInstanceDotNotation, string fieldDotNotation)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreateInstance", new object[2] { fieldInstanceDotNotation, fieldDotNotation });
		context.AddQuery(query);
	}

	[Remote]
	public void CreateCollectionInstance(string fieldDotNotation, int size)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreateCollectionInstance", new object[2] { fieldDotNotation, size });
		context.AddQuery(query);
	}

	[Remote]
	public virtual EntityIdentity GetIdentity()
	{
		ClientRuntimeContext context = base.Context;
		return new EntityIdentity(context, new ObjectPathMethod(context, base.Path, "GetIdentity", null));
	}

	[Remote]
	public virtual void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
	}

	[Remote]
	public virtual void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
		RefreshLoad();
	}

	[Remote]
	public virtual void FromXml(string xml)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "FromXml", new object[1] { xml });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> ToXml()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ToXml", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
