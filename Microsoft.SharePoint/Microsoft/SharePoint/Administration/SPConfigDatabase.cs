using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Obsolete. Represents the configuration database in a Microsoft Windows SharePoint Services deployment.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPConfigDatabase
{
	private string m_strServer;

	private string m_strDBName;

	private bool m_bNtAuth;

	private string m_strUserName;

	private string m_strPassword;

	private Version m_Version;

	/// <summary>Obsolete. Gets the name of the server that contains the configuration database. </summary>
	/// <returns>A string that contains the name of the server.</returns>
	public string Server => m_strServer;

	/// <summary>Obsolete. Gets the name of the configuration database in Microsoft SQL Server. </summary>
	/// <returns>A string that contains the name of the configuration database.</returns>
	public string Name => m_strDBName;

	/// <summary>Obsolete. Gets a Boolean value that indicates whether Microsoft Windows authentication is enabled for the configuration database. </summary>
	/// <returns>true if Windows authentication is enabled; otherwise, false.</returns>
	public bool WindowsAuthentication => m_bNtAuth;

	/// <summary>Obsolete. Gets the name of the user who owns the account for the configuration database. </summary>
	/// <returns>A string that contains the name of the user.</returns>
	public string UserName => m_strUserName;

	internal string Password => m_strPassword;

	/// <summary>Obsolete. Gets the version of the configuration database. </summary>
	/// <returns>A System.Version object that indicates the version.</returns>
	public Version Version => m_Version;

	internal SPConfigDatabase(string server, string dbname, bool bNtAuth, string username, string password, Version version)
	{
		m_strServer = server;
		m_strDBName = dbname;
		m_strUserName = username;
		m_strPassword = password;
		m_Version = version;
		m_bNtAuth = bNtAuth;
	}
}
