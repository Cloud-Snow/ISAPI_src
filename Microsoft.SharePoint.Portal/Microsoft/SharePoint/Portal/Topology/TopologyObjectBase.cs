using System;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class TopologyObjectBase
{
	private const string SPPropertyBagPortalProperties = "Microsoft.SharePoint.Portal.Properties";

	private const string PropertiesRootProperty = "properties";

	private const string PortalPropertiesRoot = "portal";

	private const string LastModifiedProperty = "LastModified";

	private const string LastModifiedUserProperty = "LastModifiedUser";

	private const string LastModifiedServerProperty = "LastModifiedServer";

	private SPPersistedObject m_PersistedObject;

	private TopologyManager m_TopologyManager;

	private string m_Properties;

	private SmartXmlNode m_PropertiesXml;

	private SmartXmlNode m_PortalPropertiesXml;

	private bool m_IsDirty = true;

	private object m_innerLock = new object();

	/// <summary>Obsolete.</summary>
	protected internal virtual TopologyManager TopologyManager
	{
		get
		{
			return m_TopologyManager;
		}
		set
		{
			m_TopologyManager = value;
			m_IsDirty = true;
		}
	}

	internal SPFarm Farm
	{
		get
		{
			SPFarm result = null;
			if (m_TopologyManager != null)
			{
				result = m_TopologyManager.Farm;
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	protected virtual SPPersistedObject PersistedObject => m_PersistedObject;

	/// <summary>Obsolete.</summary>
	public virtual Guid ID
	{
		get
		{
			if (null == PersistedObject)
			{
				return Guid.Empty;
			}
			return PersistedObject.Id;
		}
	}

	/// <summary>Obsolete.</summary>
	protected virtual Guid _ID
	{
		get
		{
			if (null == PersistedObject)
			{
				return Guid.Empty;
			}
			return PersistedObject.Id;
		}
		set
		{
			if (null == PersistedObject)
			{
				throw new InvalidOperationException("The PersistedObject property must not be null for this operation.");
			}
			PersistedObject.Id = value;
		}
	}

	/// <summary>Obsolete.</summary>
	public virtual DateTime LastModified
	{
		get
		{
			if (null != PersistedObject)
			{
				object obj = PersistedObject.Properties["LastModified"];
				if (obj != null)
				{
					return (DateTime)obj;
				}
			}
			return DateTime.MinValue;
		}
	}

	/// <summary>Obsolete.</summary>
	public virtual string LastModifiedUser
	{
		get
		{
			if (null == PersistedObject)
			{
				return null;
			}
			return (string)PersistedObject.Properties["LastModifiedUser"];
		}
	}

	/// <summary>Obsolete.</summary>
	public virtual string LastModifiedServer
	{
		get
		{
			if (null == PersistedObject)
			{
				return null;
			}
			return (string)PersistedObject.Properties["LastModifiedServer"];
		}
	}

	/// <summary>Obsolete.</summary>
	public virtual TopologyStatus Status
	{
		get
		{
			if (null == PersistedObject)
			{
				return TopologyStatus.Offline;
			}
			return TopologyManager.ConvertToSPSTopologyStatus(PersistedObject.Status);
		}
		set
		{
			if (null == PersistedObject)
			{
				throw new InvalidOperationException("The PersistedObject property must not be null for this operation.");
			}
			PersistedObject.Status = TopologyManager.ConvertToWSSTopologyStatus(value);
			m_IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	protected virtual byte[] Version
	{
		get
		{
			if (null == PersistedObject)
			{
				return null;
			}
			return BitConverter.GetBytes(PersistedObject.Version);
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	protected virtual bool IsNew
	{
		get
		{
			if (!(null == PersistedObject))
			{
				return Guid.Empty == PersistedObject.Id;
			}
			return true;
		}
	}

	/// <summary>Obsolete.</summary>
	protected virtual bool IsDirty
	{
		get
		{
			return m_IsDirty;
		}
		set
		{
			m_IsDirty = value;
		}
	}

	private string Properties => m_Properties;

	internal SmartXmlNode PropertiesXml
	{
		get
		{
			if (m_PropertiesXml == null)
			{
				lock (m_innerLock)
				{
					if (m_PropertiesXml == null)
					{
						XmlDocument xmlDocument = new XmlDocument();
						if (m_Properties != null && m_Properties.Length != 0)
						{
							try
							{
								using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(m_Properties));
								xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
								xmlDocument.Load(xmlTextReader);
							}
							catch
							{
								xmlDocument.RemoveAll();
							}
							if (xmlDocument.DocumentElement != null && "properties" != xmlDocument.DocumentElement.Name)
							{
								xmlDocument.RemoveAll();
							}
						}
						SmartXmlNode smartXmlNode = new SmartXmlNode(xmlDocument);
						m_PropertiesXml = smartXmlNode["properties"];
					}
				}
			}
			return m_PropertiesXml;
		}
	}

	internal SmartXmlNode PortalPropertiesXml
	{
		get
		{
			if (m_PortalPropertiesXml == null)
			{
				lock (m_innerLock)
				{
					if (m_PortalPropertiesXml == null)
					{
						m_PortalPropertiesXml = PropertiesXml["portal"];
					}
				}
			}
			return m_PortalPropertiesXml;
		}
	}

	/// <summary>Obsolete.</summary>
	protected TopologyObjectBase()
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="topologyManager"></param>
	protected TopologyObjectBase(TopologyManager topologyManager)
	{
		if (topologyManager == null)
		{
			throw new ArgumentNullException("topologyManager");
		}
		m_TopologyManager = topologyManager;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="force"></param>
	public virtual void Commit(bool force)
	{
		Commit();
	}

	/// <summary>Obsolete.</summary>
	public virtual void Commit()
	{
		if (null == PersistedObject)
		{
			throw new InvalidOperationException("The PersistedObject property must not be null for this operation.");
		}
		if (m_PropertiesXml != null)
		{
			m_Properties = m_PropertiesXml.OuterXml;
			PersistedObject.Properties["Microsoft.SharePoint.Portal.Properties"] = m_Properties;
		}
		else if (PersistedObject.Properties.Contains("Microsoft.SharePoint.Portal.Properties"))
		{
			PersistedObject.Properties.Remove("Microsoft.SharePoint.Portal.Properties");
		}
		try
		{
			PersistedObject.Update();
		}
		catch (InvalidOperationException innerException)
		{
			throw new DeletedConcurrencyException(50002, ID, innerException);
		}
		catch (SPUpdatedConcurrencyException innerException2)
		{
			throw new UpdatedConcurrencyException(50003, ID, innerException2);
		}
		IsDirty = false;
	}

	internal void Initialize(SPPersistedObject persistedObject)
	{
		if (null == persistedObject)
		{
			throw new ArgumentNullException("persistedObject");
		}
		m_PersistedObject = persistedObject;
		m_Properties = (string)m_PersistedObject.Properties["Microsoft.SharePoint.Portal.Properties"];
		m_PropertiesXml = null;
		m_PortalPropertiesXml = null;
		IsDirty = false;
	}
}
