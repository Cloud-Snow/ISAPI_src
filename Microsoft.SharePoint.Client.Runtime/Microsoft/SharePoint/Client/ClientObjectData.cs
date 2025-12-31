using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public sealed class ClientObjectData
{
	private string m_version;

	private Dictionary<string, object> m_properties;

	private Dictionary<string, object> m_clientObjectProperties;

	private Dictionary<string, object> m_methodReturnObjects;

	private ClientQueryInternal m_query;

	private ClientObject m_typedObject;

	private ClientObject m_associatedObject;

	private ObjectPath m_path;

	private bool m_collectionDataInited;

	private List<object> m_collectionData;

	internal string Version
	{
		get
		{
			return m_version;
		}
		set
		{
			m_version = value;
		}
	}

	public Dictionary<string, object> Properties
	{
		get
		{
			if (m_properties == null)
			{
				m_properties = new Dictionary<string, object>();
			}
			return m_properties;
		}
	}

	public Dictionary<string, object> ClientObjectProperties
	{
		get
		{
			if (m_clientObjectProperties == null)
			{
				m_clientObjectProperties = new Dictionary<string, object>();
			}
			return m_clientObjectProperties;
		}
	}

	public Dictionary<string, object> MethodReturnObjects
	{
		get
		{
			if (m_methodReturnObjects == null)
			{
				m_methodReturnObjects = new Dictionary<string, object>();
			}
			return m_methodReturnObjects;
		}
	}

	internal ClientQueryInternal Query
	{
		get
		{
			return m_query;
		}
		set
		{
			m_query = value;
		}
	}

	internal ClientObject TypedObject
	{
		get
		{
			return m_typedObject;
		}
		set
		{
			m_typedObject = value;
		}
	}

	internal ClientObject AssociatedObject
	{
		get
		{
			return m_associatedObject;
		}
		set
		{
			m_associatedObject = value;
		}
	}

	internal ObjectPath Path
	{
		get
		{
			return m_path;
		}
		set
		{
			m_path = value;
		}
	}

	internal bool CollectionDataInited
	{
		get
		{
			return m_collectionDataInited;
		}
		set
		{
			m_collectionDataInited = value;
		}
	}

	internal List<object> CollectionData
	{
		get
		{
			if (m_collectionData == null)
			{
				m_collectionData = new List<object>();
			}
			return m_collectionData;
		}
		set
		{
			m_collectionData = value;
		}
	}

	public ClientObjectData()
	{
	}
}
