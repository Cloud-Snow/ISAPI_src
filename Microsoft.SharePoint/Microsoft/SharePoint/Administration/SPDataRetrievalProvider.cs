using System.Collections.ObjectModel;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents data-retrieval service settings for a Web application.</summary>
[Guid("A37630D9-3D77-448f-BA5B-8F0117DA9656")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDataRetrievalProvider : SPAutoSerializingObject
{
	[Persisted]
	private bool m_Enabled = true;

	[Persisted]
	private int m_MaxResponseSize = 10000;

	[Persisted]
	private bool m_Update;

	[Persisted]
	private int m_Timeout = 30;

	[Persisted]
	private bool m_dataSrcCtrlEnabled = true;

	[Persisted]
	private Collection<string> m_OleDbProviders = new Collection<string>();

	/// <summary>Gets or sets a Boolean value that specifies whether to enable data-retrieval services to process query requests.</summary>
	/// <returns>true to enable data-retrieval services; otherwise, false. The default value is true.</returns>
	public bool Enabled
	{
		get
		{
			return m_Enabled;
		}
		set
		{
			m_Enabled = value;
		}
	}

	/// <summary>Gets or sets the maximum size of the SOAP response that the data source returns to the data-retrieval service.</summary>
	/// <returns>A 32-bit integer that specifies the size in bytes. The default value is 10000.</returns>
	public int MaximumResponseSize
	{
		get
		{
			return m_MaxResponseSize;
		}
		set
		{
			m_MaxResponseSize = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to enable update query support.</summary>
	/// <returns>true to enable update query support; otherwise, false. The default value is false.</returns>
	public bool UpdateAllowed
	{
		get
		{
			return m_Update;
		}
		set
		{
			m_Update = value;
		}
	}

	/// <summary>Gets or sets the time in seconds before the data-retrieval service times out if the data source does not respond.</summary>
	/// <returns>A 32-bit integer that specifies the time in seconds. The default value is 30.</returns>
	public int RequestTimeout
	{
		get
		{
			return m_Timeout;
		}
		set
		{
			m_Timeout = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to enable data source controls so that query requests can be processed.</summary>
	/// <returns>true to enable data source controls; otherwise, false. The default value is true.</returns>
	public bool DataSourceControlEnabled
	{
		get
		{
			return m_dataSrcCtrlEnabled;
		}
		set
		{
			m_dataSrcCtrlEnabled = value;
		}
	}

	/// <summary>Gets the list of OLEDB providers that are used in the Web application.</summary>
	/// <returns>A System.Collections.ObjectModel.Collection object that contains the list of OLEDB providers. By default, the following providers are included:DB2OLEDBIBMDADB2MSDAORAOraOLEDB.OracleSQLOLEDB</returns>
	public Collection<string> OleDbProviders => m_OleDbProviders;

	public SPDataRetrievalProvider()
	{
	}
}
