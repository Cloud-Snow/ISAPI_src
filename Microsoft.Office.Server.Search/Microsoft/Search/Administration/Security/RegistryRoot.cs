using Microsoft.Office.Server.Diagnostics;
using Microsoft.Win32;

namespace Microsoft.Search.Administration.Security;

internal class RegistryRoot : Microsoft.Search.Administration.Security.Registry
{
	private string m_SearchRegistryRoot;

	protected string SearchRegistryRoot => m_SearchRegistryRoot;

	internal RegistryRoot(string stringUserProcessGroup, string stringAdminProcessGroup, string stringSearchRegistryRoot)
		: base(stringUserProcessGroup, stringAdminProcessGroup)
	{
		m_SearchRegistryRoot = stringSearchRegistryRoot;
	}

	protected RegistryRoot(string stringSearchRegistryRoot)
	{
		m_SearchRegistryRoot = stringSearchRegistryRoot;
	}

	internal override bool Provision()
	{
		using (GetRegistryKey(Registry.LocalMachine, SearchRegistryRoot))
		{
		}
		return true;
	}

	internal override void Unprovision()
	{
	}

	internal void EnsureACL(string username)
	{
		ULS.SendTraceTag(1684878958u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ensuring that the Search service has access to its registry hive...");
		ConfigureCommonACL(Registry.LocalMachine, SearchRegistryRoot, username);
	}
}
