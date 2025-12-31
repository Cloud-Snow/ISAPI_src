using System;
using System.DirectoryServices;
using System.Runtime.InteropServices;
using System.Security;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.Security;

internal class LdapDistinguishedNameManager : IDisposable
{
	private IntPtr ldapConnection;

	private string m_hostname;

	private uint m_port;

	private bool m_ssl;

	private string m_userContainer;

	private uint m_scope;

	private string m_username;

	private SecureString m_password;

	internal LdapDistinguishedNameManager(string hostname, int port, bool ssl, string userContainer, string username, string password, SearchScope scope)
	{
		m_hostname = hostname;
		m_port = checked((uint)port);
		m_ssl = ssl;
		m_userContainer = userContainer;
		m_username = username;
		m_password = SPSecureString.FromString(password);
		switch (scope)
		{
		case SearchScope.Base:
			m_scope = 0u;
			break;
		case SearchScope.OneLevel:
			m_scope = 1u;
			break;
		case SearchScope.Subtree:
			m_scope = 2u;
			break;
		}
	}

	~LdapDistinguishedNameManager()
	{
		ULS.SendTraceTag(1869375585u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Medium, "LdapDistinguishedNameManager did not dispose of resources as expected.");
		Dispose();
	}

	public void Dispose()
	{
		if (ldapConnection != IntPtr.Zero)
		{
			Microsoft.Office.Server.Security.LdapNativeMethods.ldap_unbind(ldapConnection);
		}
		GC.SuppressFinalize(this);
	}

	internal void EnsureConnection()
	{
		if (ldapConnection != IntPtr.Zero)
		{
			return;
		}
		uint num = 0u;
		ldapConnection = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_sslinit(m_hostname, m_port, m_ssl ? 1 : 0);
		if (ldapConnection == IntPtr.Zero)
		{
			num = Microsoft.Office.Server.Security.LdapNativeMethods.LdapGetLastError();
			ULS.SendTraceTag(1869375586u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Ldap Provider: Error initializing LDAP connection to '{0}' (error code = {1}).", m_hostname, num);
			return;
		}
		num = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_connect(ldapConnection, IntPtr.Zero);
		if (num != 0)
		{
			ULS.SendTraceTag(1869375587u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Ldap Provider: Error connecting to LDAP server '{0}' (error code = {1}).", m_hostname, num);
		}
		else if (m_username != null && m_password != null)
		{
			num = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_bind_s(ldapConnection, m_username, SPSecureString.ToString(m_password), 128u);
			if (num != 0)
			{
				ULS.SendTraceTag(1936417890u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Ldap Provider: Error binding to LDAP server '{0}' with simple authentication method (error code = {1}).", m_hostname, num);
			}
		}
	}

	internal string GetDistinguishedName(string uniqueUserFilter)
	{
		EnsureConnection();
		IntPtr ldapMessage = IntPtr.Zero;
		IntPtr intPtr = IntPtr.Zero;
		uint num = 0u;
		try
		{
			num = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_search_s(ldapConnection, m_userContainer, m_scope, uniqueUserFilter, null, 0u, out ldapMessage);
			if (num != 0)
			{
				ULS.SendTraceTag(1869375588u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Medium, "Ldap Provider: Error issuing search request to LDAP server '{0}' (error code = {1}).", m_hostname, num);
				return null;
			}
			if (ldapMessage == IntPtr.Zero)
			{
				ULS.SendTraceTag(1869375589u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Medium, "Ldap Provider: Search request to LDAP server '{0}' came back empty.", m_hostname);
				return null;
			}
			IntPtr intPtr2 = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_first_entry(ldapConnection, ldapMessage);
			if (intPtr2 == IntPtr.Zero)
			{
				ULS.SendTraceTag(1869375590u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, "Ldap Provider: Search request to LDAP server '{0}' succeeded but user filter '{1}' returned no results.", m_hostname, uniqueUserFilter);
				return null;
			}
			intPtr = Microsoft.Office.Server.Security.LdapNativeMethods.ldap_get_dn(ldapConnection, intPtr2);
			if (intPtr == IntPtr.Zero)
			{
				num = Microsoft.Office.Server.Security.LdapNativeMethods.LdapGetLastError();
				ULS.SendTraceTag(1869375591u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Medium, "Ldap Provider: User distinguished name lookup to LDAP server failed '{0}' (error code = {1}).", m_hostname, num);
				return null;
			}
			return Marshal.PtrToStringUni(intPtr);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375592u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Medium, "Ldap Provider: Unknown error looking up distinguished name on server '{0}' for user filter '{1}': {2}.", m_hostname, uniqueUserFilter, ex);
			return null;
		}
		finally
		{
			if (ldapMessage != IntPtr.Zero)
			{
				Microsoft.Office.Server.Security.LdapNativeMethods.ldap_msgfree(ldapMessage);
			}
			if (intPtr != IntPtr.Zero)
			{
				Microsoft.Office.Server.Security.LdapNativeMethods.ldap_memfree(intPtr);
			}
		}
	}
}
