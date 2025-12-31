using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a front-end Web server in a server farm. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPWebServer
{
	private Guid m_gId;

	private string m_sName;

	private string m_sHostName;

	private int m_lAdminPort;

	private bool m_bSsl;

	private Uri m_uAdminPortUrl;

	/// <summary>Gets the name of the Web server. </summary>
	/// <returns>A string that contains the name of the Web server.</returns>
	public string Name => m_sName;

	/// <summary>Gets the address of the Web server. </summary>
	/// <returns>A string that contains the address of the Web server.</returns>
	public string Address => m_sHostName;

	/// <summary>Gets the administration port number for the Web server. </summary>
	/// <returns>A 32-bit integer that specifies the port number.</returns>
	public int AdminPort => m_lAdminPort;

	/// <summary>Gets the GUID for the Web server. </summary>
	/// <returns>The GUID for the Web server.</returns>
	public Guid Id => m_gId;

	/// <summary>Gets the URL for the administration port of the Web server. </summary>
	/// <returns>An absolute URI that specifies the URL in the form http://<paramref name="Server_Name" />:<paramref name="Port_Number" />/.</returns>
	public Uri AdminPortUrl
	{
		get
		{
			if (m_uAdminPortUrl == null)
			{
				string text = "";
				text = ((!m_bSsl) ? "http://" : "https://");
				text += m_sHostName;
				text += ':';
				text += m_lAdminPort;
				m_uAdminPortUrl = new Uri(text);
			}
			return m_uAdminPortUrl;
		}
	}

	internal SPWebServer(Guid gId)
	{
		SPServer sPServer = SPFarm.Local.Servers[gId];
		SPWebService value = SPFarm.Local.Services.GetValue<SPWebService>(SPConstants.AdminObjectName);
		SPAdministrationWebApplication value2 = value.WebApplications.GetValue<SPAdministrationWebApplication>();
		m_gId = sPServer.Id;
		m_sName = sPServer.Name;
		m_sHostName = sPServer.Name;
		Uri responseUri = value2.GetResponseUri(SPUrlZone.Default);
		m_lAdminPort = responseUri.Port;
		m_bSsl = responseUri.Scheme == Uri.UriSchemeHttps;
	}
}
