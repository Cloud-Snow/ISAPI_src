using System;

namespace Microsoft.SharePoint.Client;

[AttributeUsage(AttributeTargets.Assembly)]
public class ClientTypeAssemblyAttribute : Attribute
{
	public Type ScriptTypeFactory { get; set; }

	public ClientTypeAssemblyAttribute()
	{
	}
}
