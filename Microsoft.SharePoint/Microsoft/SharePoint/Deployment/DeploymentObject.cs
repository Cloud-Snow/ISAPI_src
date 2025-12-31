using System;

namespace Microsoft.SharePoint.Deployment;

internal class DeploymentObject
{
	private SPObjectType m_objectType;

	private Type m_type;

	private object m_spobject;

	private Guid m_id;

	private bool m_isDeleted;

	private bool m_isSiteRename;

	private bool m_isProvisioned;

	private Guid m_parentWebId;

	private string m_parentWebUrl;

	private string m_url;

	private Guid m_parentId;

	private SPContentTypeId m_contentTypeId;

	public Guid Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	public SPObjectType ObjectType
	{
		get
		{
			return m_objectType;
		}
		set
		{
			if (value < SPObjectType.Min || value >= SPObjectType.Max)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_objectType = value;
		}
	}

	public object SPObject
	{
		get
		{
			return m_spobject;
		}
		set
		{
			m_spobject = value;
		}
	}

	public Type Type
	{
		get
		{
			return m_type;
		}
		set
		{
			m_type = value;
		}
	}

	public Guid ParentId
	{
		get
		{
			return m_parentId;
		}
		set
		{
			m_parentId = value;
		}
	}

	public string Url
	{
		get
		{
			return m_url;
		}
		set
		{
			m_url = value;
		}
	}

	public Guid ParentWebId
	{
		get
		{
			return m_parentWebId;
		}
		set
		{
			m_parentWebId = value;
		}
	}

	public string ParentWebUrl
	{
		get
		{
			return m_parentWebUrl;
		}
		set
		{
			m_parentWebUrl = value;
		}
	}

	public bool IsDeleted
	{
		get
		{
			return m_isDeleted;
		}
		set
		{
			m_isDeleted = value;
		}
	}

	public bool IsSiteRename
	{
		get
		{
			return m_isSiteRename;
		}
		set
		{
			m_isSiteRename = value;
		}
	}

	public bool IsProvisioned
	{
		get
		{
			return m_isProvisioned;
		}
		set
		{
			m_isProvisioned = value;
		}
	}

	public SPContentTypeId ContentTypeId
	{
		get
		{
			return m_contentTypeId;
		}
		set
		{
			m_contentTypeId = value;
		}
	}

	public DeploymentObject()
	{
	}

	public DeploymentObject(Guid id, SPObjectType objectType, string url)
	{
		m_id = id;
		m_objectType = objectType;
		m_url = url;
	}
}
