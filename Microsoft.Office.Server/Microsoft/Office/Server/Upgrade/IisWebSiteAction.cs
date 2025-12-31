using System;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class IisWebSiteAction : SPAction
{
	private string m_ApplicationRootDirectoryPath;

	protected SPIisWebSite SPIisWebSite => base.UpgradableObject as SPIisWebSite;

	protected IisWebSiteSequence IisWebSiteSequence => base.SPSequence as IisWebSiteSequence;

	protected string ApplicationRootDirectoryPath
	{
		get
		{
			if (m_ApplicationRootDirectoryPath == null)
			{
				int instanceId = SPIisWebSite.InstanceId;
				try
				{
					base.Log.InfoTag(2467522u, string.Format(CultureInfo.InvariantCulture, "Obtaining home directory path for IIS Instance id={0}", new object[1] { instanceId }));
					string path = "IIS://LocalHost/W3SVC/" + instanceId.ToString(CultureInfo.InvariantCulture) + "/ROOT";
					using (DirectoryEntry directoryEntry = new DirectoryEntry(path))
					{
						m_ApplicationRootDirectoryPath = directoryEntry.Properties["Path"].Value.ToString();
					}
					base.Log.InfoTag(2467523u, string.Format(CultureInfo.InvariantCulture, "Home directory path for IIS Instance id={0} is {1}", new object[2] { instanceId, m_ApplicationRootDirectoryPath }));
				}
				catch (Exception ex)
				{
					base.Log.InfoTag(2467524u, string.Format(CultureInfo.InvariantCulture, "Exception getting the path of the virtual root for IIS_InstanceId={0}. Exception={1}", new object[2]
					{
						instanceId,
						ex.ToString()
					}));
					throw;
				}
			}
			return m_ApplicationRootDirectoryPath;
		}
	}

	protected string ApplicationWebConfigurationPath => Path.Combine(ApplicationRootDirectoryPath, "web.config");
}
