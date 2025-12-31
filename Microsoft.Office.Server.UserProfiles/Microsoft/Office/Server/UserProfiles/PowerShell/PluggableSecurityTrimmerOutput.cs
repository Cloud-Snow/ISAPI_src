using System.Collections.Specialized;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

internal sealed class PluggableSecurityTrimmerOutput
{
	public int PlugInId { get; set; }

	public string ClassName { get; set; }

	public NameValueCollection CustomProperties { get; set; }

	public PluggableSecurityTrimmerOutput(int plugInId, string className, NameValueCollection customProperties)
	{
		PlugInId = plugInId;
		ClassName = className;
		CustomProperties = customProperties;
	}
}
