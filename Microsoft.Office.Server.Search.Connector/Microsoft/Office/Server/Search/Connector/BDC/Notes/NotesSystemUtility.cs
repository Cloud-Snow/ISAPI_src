using System.Net;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Connector.BDC.Notes;

public class NotesSystemUtility : StructuredRepositorySystemUtility<NotesWebApplicationProxy>
{
	private static NotesWebApplicationProxy GetApplicationProxy()
	{
		NotesWebApplicationProxy notesWebApplicationProxy = null;
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			NotesWebServiceProxy value = local.ServiceProxies.GetValue<NotesWebServiceProxy>();
			if (value != null)
			{
				notesWebApplicationProxy = value.ApplicationProxies.GetValue<NotesWebApplicationProxy>(StringResourceManager.GetString(LocStringId.LotusNotesConnectorWebServiceName));
				if (notesWebApplicationProxy == null)
				{
					foreach (SPServiceApplicationProxy applicationProxy in value.ApplicationProxies)
					{
						notesWebApplicationProxy = applicationProxy as NotesWebApplicationProxy;
						if (notesWebApplicationProxy != null)
						{
							break;
						}
					}
				}
			}
		}
		return notesWebApplicationProxy;
	}

	protected override NotesWebApplicationProxy CreateProxy()
	{
		return GetApplicationProxy();
	}

	protected override void DisposeProxy(NotesWebApplicationProxy proxy)
	{
	}

	protected override void SetConnectionString(NotesWebApplicationProxy proxy, string connectionString)
	{
	}

	protected override void SetCredentials(NotesWebApplicationProxy proxy, string userName, string passWord)
	{
	}

	protected override void SetCookies(NotesWebApplicationProxy proxy, CookieContainer cookies)
	{
	}

	protected override void SetCertificates(NotesWebApplicationProxy proxy, X509CertificateCollection certificates)
	{
	}

	protected override void SetProxyServerInfo(NotesWebApplicationProxy proxy, string proxyServerName, string bypassList, bool bypassProxyForLocalAddress)
	{
	}
}
