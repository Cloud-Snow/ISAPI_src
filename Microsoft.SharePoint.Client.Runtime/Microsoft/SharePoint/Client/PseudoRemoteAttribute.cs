using System;

namespace Microsoft.SharePoint.Client;

public class PseudoRemoteAttribute : Attribute
{
	public string Name { get; set; }

	public PseudoRemoteAttribute()
	{
	}
}
