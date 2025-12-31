using System;

namespace Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.WebService;

/// <summary>Specifies the different authentication modes that the Business Data Catalog can authenticate against Web Service systems.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
public enum HttpAuthenticationMode
{
	/// <summary>Pass-through authentication refers to the ability of the operating system to pass a client's authentication information to the back-end server. The Business Data Catalog supports pass-through authentication for both database and Web service connections. When you use pass-through authentication, you simply authenticate as the identity of the end user.</summary>
	PassThrough = 0,
	/// <summary>If a user logs on with Windows Authentication, IIS impersonates that particular account. So while IIS runs under the Application Pool Identity, it impersonates the logged-on user, and the request runs under the user’s impersonation before it is passed forward. </summary>
	RevertToSelf = 2,
	/// <summary>Microsoft Office SharePoint Server 2007 authenticates Web service systems by using credentials other than those from Windows Authentication from its default SSO service. These credentials are used for basic or digest authentication, depending on the configuration of the Web services server. Because basic and digest authentication do not adequately protect credentials, you should use SSL or IPSec or both to secure communication between the Web services server and the server running the Business Data Catalog. </summary>
	Credentials = 3,
	/// <summary>Microsoft Office SharePoint Server 2007 authenticates by using Microsoft Windows credentials from its default single sign-on (SSO) service.</summary>
	WindowsCredentials = 4
}
