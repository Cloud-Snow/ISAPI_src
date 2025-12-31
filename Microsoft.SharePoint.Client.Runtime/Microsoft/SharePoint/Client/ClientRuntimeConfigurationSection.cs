using System.Configuration;
using System.Web.Configuration;

namespace Microsoft.SharePoint.Client;

internal sealed class ClientRuntimeConfigurationSection : ConfigurationSection
{
	internal const string ConfigNodePath = "microsoft.sharepoint.client/clientRuntime";

	[ConfigurationProperty("typeAssemblies")]
	internal AssemblyCollection TypeAssemblies => (AssemblyCollection)base["typeAssemblies"];
}
