using System;

namespace Microsoft.SharePoint.Client;

public class RemoteAttribute : Attribute
{
	public string Name { get; set; }

	public RemoteAttribute()
	{
	}
}
