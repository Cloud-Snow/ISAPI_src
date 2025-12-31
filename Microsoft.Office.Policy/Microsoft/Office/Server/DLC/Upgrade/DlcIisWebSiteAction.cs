using System;
using System.DirectoryServices;
using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.DLC.Upgrade;

internal abstract class DlcIisWebSiteAction : SPAction
{
	private string appWebConfigPath;

	protected SPIisWebSite SPIisWebSite => (SPIisWebSite)base.UpgradableObject;

	protected DlcIisWebSiteSequence DlcIisWebSiteSequence => base.SPSequence as DlcIisWebSiteSequence;

	protected string AppWebConfigPath
	{
		get
		{
			if (appWebConfigPath == null)
			{
				int instanceId = SPIisWebSite.InstanceId;
				try
				{
					base.Log.DebugTag(2467460u, string.Format(CultureInfo.CurrentCulture, "Obtaining VrPath for IIS Instance id={0}", new object[1] { instanceId }));
					string path = "IIS://LocalHost/W3SVC/" + instanceId.ToString(CultureInfo.InvariantCulture) + "/ROOT";
					DirectoryEntry directoryEntry = new DirectoryEntry(path);
					appWebConfigPath = directoryEntry.Properties["Path"].Value.ToString();
					directoryEntry.Dispose();
					base.Log.DebugTag(2467461u, string.Format(CultureInfo.CurrentCulture, "VrPath for IIS Instance id={0} is {1}", new object[2] { instanceId, appWebConfigPath }));
				}
				catch (Exception ex)
				{
					string output = string.Format(CultureInfo.CurrentCulture, "Exception getting the path of the virtual root for IIS_InstanceId={0}. Exception={1}", new object[2]
					{
						instanceId,
						ex.ToString()
					});
					base.Log.DebugTag(2467462u, output);
				}
			}
			return appWebConfigPath;
		}
	}

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}
}
