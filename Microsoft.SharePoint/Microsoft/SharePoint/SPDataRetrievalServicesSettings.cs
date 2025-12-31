using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Obsolete. Use the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to access the data-retrieval service settings for a Web application instead. (In Windows SharePoint Services 2.0, the SPDataRetrievalServucesSettings class represented the data-retrieval service settings that are used on a virtual server.)</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPDataRetrievalServicesSettings
{
	private SPWebApplication m_Application;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.Enabled" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to specify whether to enable data-retrieval services to process query requests. (In Windows SharePoint Services 2.0, the ServicesEnabled property returned a Boolean value that indicated whether data retrieval services are enabled in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>true if data retrieval services are enabled; otherwise, false.</returns>
	public bool ServicesEnabled => m_Application.DataRetrievalProvider.Enabled;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.MaximumResponseSize" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to specify the maximum size of the SOAP response that the data source returns to the data-retrieval service. (In Windows SharePoint Services 2.0, the MaxResponseSize property returned the maximum size in kilobytes for responses that are returned from the data retrieval service adapter that is used in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A 32-bit integer that indicates the number of kilobytes.</returns>
	public int MaxResponseSize => m_Application.DataRetrievalProvider.MaximumResponseSize;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.UpdateAllowed" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to specify whether to enable update query support. (In Windows SharePoint Services 2.0, the UpdateAllowed property returned a Boolean value that indicated whether a data retrieval service adapter can run queries that update the database, and is maintained for backward compatibility.)</summary>
	/// <returns>true if all data retrieval service adapters can be updated; otherwise, false.</returns>
	public bool UpdateAllowed => m_Application.DataRetrievalProvider.UpdateAllowed;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.RequestTimeout" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to specify the time in seconds before the data-retrieval service times out if the data source does not respond. (In Windows SharePoint Services 2.0, the RequestTimeout property returned the number of seconds that transpire before requests that are made to the data source time out, and is maintained for backward compatibility.)</summary>
	/// <returns>A 32-bit integer that indicates the number of seconds.</returns>
	public int RequestTimeout => m_Application.DataRetrievalProvider.RequestTimeout;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.DataSourceControlEnabled" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to specify whether to enable data source controls so that query requests can be processed. (In Windows SharePoint Services 2.0, the DataSourceControlEnabled property returned a Boolean value that indicated whether data source controls are enabled in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>true if data source controls are enabled; otherwise, false.</returns>
	public bool DataSourceControlEnabled => m_Application.DataRetrievalProvider.DataSourceControlEnabled;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.Administration.SPDataRetrievalProvider.OleDbProviders" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPDataRetrievalProvider" /> class to get the list of OLEDB providers that are used in the Web application. (In Windows SharePoint Services 2.0, the EnabledOleDbProviders property returned the names of OLE DB providers that are enabled in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A string array that contains the list of OLE DB providers that are enabled, which includes DB2OLEDB, IBMDADB2, MSDAORA, OraOLEDB.Oracle, and SQLOLEDB.</returns>
	public string[] EnabledOleDbProviders
	{
		get
		{
			Collection<string> oleDbProviders = m_Application.DataRetrievalProvider.OleDbProviders;
			string[] array = new string[oleDbProviders.Count];
			oleDbProviders.CopyTo(array, 0);
			return array;
		}
	}

	internal SPDataRetrievalServicesSettings(SPWeb spweb)
	{
		m_Application = spweb.Site.WebApplication;
		if (m_Application.InheritDataRetrievalSettings)
		{
			m_Application = SPAdministrationWebApplication.GetInstanceLocalToFarm(m_Application.Farm);
		}
	}
}
