using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using System.Xml.Linq;
using Windows.ApplicationModel;
using Windows.Storage;
using Windows.Storage.Streams;

namespace Microsoft.SharePoint.Client;

public sealed class WindowsStorePlatformService : PlatformService
{
	private const string ConfigFilePath = "Microsoft.SharePoint.Client.config";

	private const string XNameProxyAssemblies = "proxyAssemblies";

	private const string XNameProxyAssembly = "proxyAssembly";

	protected override async Task<IEnumerable<Assembly>> GetClientTypeAssembliesAsync()
	{
		Package package = Package.Current;
		StorageFolder folder = package.InstalledLocation;
		List<Assembly> ret = new List<Assembly>();
		Task<IReadOnlyList<StorageFile>> getFilesTask = folder.GetFilesAsync().AsTask<IReadOnlyList<StorageFile>>();
		IEnumerator<StorageFile> enumerator = (await getFilesTask.ConfigureAwait(continueOnCapturedContext: false)).GetEnumerator();
		using (IEnumerator<StorageFile> enumerator2 = enumerator)
		{
			while (enumerator2.MoveNext())
			{
				StorageFile file = enumerator2.Current;
				if (!file.Name.Equals("Microsoft.SharePoint.Client.config", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				foreach (string item2 in await GetProxyAssemblies(file))
				{
					AssemblyName assemblyRef = new AssemblyName(item2);
					try
					{
						Assembly item = Assembly.Load(assemblyRef);
						ret.Add(item);
					}
					catch (Exception)
					{
					}
				}
				break;
			}
		}
		return ret;
	}

	private static async Task<IEnumerable<string>> GetProxyAssemblies(StorageFile file)
	{
		List<string> ret = new List<string>();
		using (StreamReader textReader = new StreamReader(((IInputStream)(object)(await file.OpenReadAsync())).AsStreamForRead()))
		{
			XDocument xDocument = XDocument.Load((TextReader)textReader);
			XElement xElement = xDocument.Root.Element("proxyAssemblies");
			if (xElement != null)
			{
				foreach (XElement item in xElement.Elements("proxyAssembly"))
				{
					ret.Add(item.Value.Trim());
				}
			}
		}
		return ret;
	}
}
