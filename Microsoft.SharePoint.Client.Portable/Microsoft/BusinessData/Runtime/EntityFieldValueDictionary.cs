using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Runtime;

[ScriptType("SP.BusinessData.Runtime.EntityFieldValueDictionary", ServerTypeId = "{5bc2b16a-0bee-449a-9ef0-8a504ca2ad22}")]
public sealed class EntityFieldValueDictionary : ClientObject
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
	public EntityFieldValueDictionary(ClientRuntimeContext context, ObjectPath objectPath)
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
	public void FromXml(string xml)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && xml == null)
		{
			throw ClientUtility.CreateArgumentNullException("xml");
		}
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

	[Remote]
	public void CreateInstance(string fieldInstanceDotNotation, string fieldDotNotation)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (fieldInstanceDotNotation == null)
			{
				throw ClientUtility.CreateArgumentNullException("fieldInstanceDotNotation");
			}
			if (fieldInstanceDotNotation != null && fieldInstanceDotNotation.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("fieldInstanceDotNotation");
			}
			if (fieldDotNotation == null)
			{
				throw ClientUtility.CreateArgumentNullException("fieldDotNotation");
			}
			if (fieldDotNotation != null && fieldDotNotation.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("fieldDotNotation");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "CreateInstance", new object[2] { fieldInstanceDotNotation, fieldDotNotation });
		context.AddQuery(query);
	}

	[Remote]
	public void CreateCollectionInstance(string fieldDotNotation, int size)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (fieldDotNotation == null)
			{
				throw ClientUtility.CreateArgumentNullException("fieldDotNotation");
			}
			if (fieldDotNotation != null && fieldDotNotation.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("fieldDotNotation");
			}
			if (size < 0)
			{
				throw ClientUtility.CreateArgumentException("size");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "CreateCollectionInstance", new object[2] { fieldDotNotation, size });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<int> GetCollectionSize(string fieldDotNotation)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetCollectionSize", new object[1] { fieldDotNotation });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	internal void SetFieldValue(string fieldDotNotation, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldDotNotation] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValue", new object[2] { fieldDotNotation, value });
		context?.AddQuery(query);
	}
}
