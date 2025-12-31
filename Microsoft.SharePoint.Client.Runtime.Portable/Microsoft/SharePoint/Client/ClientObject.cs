using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

public abstract class ClientObject : IFromJson
{
	private ClientRuntimeContext m_context;

	private ClientObjectData m_objectData;

	private ClientObjectCollection m_parentCollection;

	private bool m_setAsNull;

	public ClientRuntimeContext Context => m_context;

	public object Tag { get; set; }

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ObjectPath Path => m_objectData.Path;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public string ObjectVersion
	{
		get
		{
			return m_objectData.Version;
		}
		set
		{
			m_objectData.Version = value;
		}
	}

	protected internal ClientObjectData ObjectData => m_objectData;

	internal ClientQueryInternal Query
	{
		get
		{
			ClientQueryInternal clientQueryInternal = m_objectData.Query;
			if (clientQueryInternal == null || clientQueryInternal != Context.PendingRequest.LastAction)
			{
				clientQueryInternal = new ClientQueryInternal(this, null, subQuery: false, null);
				m_objectData.Query = clientQueryInternal;
				Context.AddQueryIdAndResultObject(clientQueryInternal.Id, this);
				Context.AddQuery(clientQueryInternal);
				Context.AddObjectToQueryCleanupList(this);
				SelectExistingScalarProperties(clientQueryInternal);
				LoadExpandoFields();
			}
			return clientQueryInternal;
		}
	}

	internal ClientObjectCollection ParentCollection
	{
		get
		{
			return m_parentCollection;
		}
		set
		{
			m_parentCollection = value;
		}
	}

	[PseudoRemote]
	public bool? ServerObjectIsNull
	{
		get
		{
			if (m_setAsNull)
			{
				return true;
			}
			ObjectPath path = Path;
			if (path == null)
			{
				return false;
			}
			return path.ServerObjectIsNull;
		}
	}

	public ClientObject TypedObject
	{
		get
		{
			if (ObjectData.TypedObject == null)
			{
				return this;
			}
			return ObjectData.TypedObject;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected ClientObject(ClientRuntimeContext context, ObjectPath objectPath)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
		m_objectData = new ClientObjectData();
		m_objectData.Path = objectPath;
	}

	protected void CheckUninitializedProperty(string propName)
	{
		if (ServerObjectIsNull.HasValue && ServerObjectIsNull.Value)
		{
			if (Path != null && !string.IsNullOrEmpty(Path.ObjectName))
			{
				throw new ServerObjectNullReferenceException(Resources.GetString("NamedServerObjectIsNull", Path.ObjectName));
			}
			throw new ServerObjectNullReferenceException();
		}
		if (!m_objectData.Properties.ContainsKey(propName))
		{
			throw new PropertyOrFieldNotInitializedException(Resources.GetString("NamedPropertyHasNotBeenInitialized", propName));
		}
	}

	internal void SetObjectDataFrom(ClientObject otherObject)
	{
		m_objectData = otherObject.m_objectData;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public virtual void FromJson(JsonReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		if (reader.PeekTokenType() == JsonTokenType.Null)
		{
			SetAsNull();
			reader.ReadObject();
			return;
		}
		reader.ReadObjectStart();
		while (reader.PeekTokenType() != JsonTokenType.ObjectEnd)
		{
			string text = reader.PeekName();
			if (InitOnePropertyFromJson(text, reader))
			{
				continue;
			}
			switch (text)
			{
			case "_ObjectType_":
				reader.ReadName();
				reader.ReadObject();
				break;
			case "_ObjectIdentity_":
			{
				reader.ReadName();
				string identity = reader.ReadString();
				ObjectPath objectPath = new ObjectPathIdentity(Context, identity);
				if (m_objectData.Path != null)
				{
					objectPath.Id = m_objectData.Path.Id;
				}
				m_objectData.Path = objectPath;
				objectPath.ServerObjectIsNull = false;
				Context.AddObjectPath(objectPath);
				break;
			}
			case "_ObjectVersion_":
			{
				reader.ReadName();
				string version = reader.ReadString();
				m_objectData.Version = version;
				break;
			}
			default:
				InitNonPropertyFieldFromJson(text, reader);
				break;
			}
		}
		reader.ReadObjectEnd();
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public virtual bool CustomFromJson(JsonReader reader)
	{
		return false;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected virtual bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		return false;
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected virtual void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		reader.ReadName();
		reader.ReadObject();
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public void Retrieve()
	{
		Query.SelectAllProperties();
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public void Retrieve(params string[] propertyNames)
	{
		ClientQueryInternal query = Query;
		if (propertyNames != null)
		{
			foreach (string propertyName in propertyNames)
			{
				query.Select(propertyName);
			}
		}
	}

	public virtual void RefreshLoad()
	{
		ClientQueryInternal query = Query;
		SelectExistingScalarProperties(query);
	}

	public bool IsPropertyAvailable(string propertyName)
	{
		return m_objectData.Properties.ContainsKey(propertyName);
	}

	public bool IsObjectPropertyInstantiated(string propertyName)
	{
		return m_objectData.ClientObjectProperties.ContainsKey(propertyName);
	}

	private void SelectExistingScalarProperties(ClientQueryInternal query)
	{
		foreach (string key in m_objectData.Properties.Keys)
		{
			query.Select(key);
		}
	}

	protected virtual void LoadExpandoFields()
	{
	}

	internal virtual void CleanupQuery()
	{
		m_objectData.Query = null;
	}

	protected void RemoveFromParentCollection()
	{
		if (m_parentCollection != null)
		{
			m_parentCollection.RemoveChild(this);
		}
	}

	internal void SetAsNull()
	{
		m_setAsNull = true;
	}

	protected internal void UpdateClientObjectPropertyType(string propertyName, object propertyValue, JsonReader reader)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw ClientUtility.CreateArgumentNullException("propertyName");
		}
		if (propertyValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("propertyValue");
		}
		if (reader == null)
		{
			throw ClientUtility.CreateArgumentNullException("reader");
		}
		if (!(propertyValue is ClientObject clientObject))
		{
			throw ClientUtility.CreateArgumentException("propertyValue");
		}
		if (!ObjectData.ClientObjectProperties.ContainsKey(propertyName))
		{
			throw ClientUtility.CreateArgumentException("propertyName");
		}
		if (reader.PeekTokenType() == JsonTokenType.ObjectStart && reader.PeekObjectType(out var objectType))
		{
			Type typeFromScriptType = ScriptTypeMap.GetTypeFromScriptType(objectType);
			if ((object)typeFromScriptType != null && (object)typeFromScriptType != propertyValue.GetType() && ClientUtility.IsAssignableFrom(propertyValue.GetType(), typeFromScriptType) && ScriptTypeMap.CreateObjectFromScriptType(objectType, Context) is ClientObject clientObject2)
			{
				clientObject.SetTypedObject(clientObject2);
				ObjectData.ClientObjectProperties[propertyName] = clientObject2;
			}
		}
	}

	internal void SetTypedObject(ClientObject typedObject)
	{
		ObjectData.TypedObject = typedObject;
		if (ObjectData.AssociatedObject != null)
		{
			ObjectData.AssociatedObject = typedObject;
		}
		typedObject.SetObjectDataFrom(this);
	}
}
