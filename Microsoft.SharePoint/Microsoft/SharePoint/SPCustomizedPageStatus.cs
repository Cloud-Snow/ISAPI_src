using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the customization status of a Windows SharePoint Services page.</summary>
[ClientCallableType(Name = "CustomizedPageStatus")]
[Flags]
[SubsetCallableType]
public enum SPCustomizedPageStatus
{
	/// <summary>The page was never cached.</summary>
	None = 0,
	/// <summary>The page is cached and has not been customized.</summary>
	Uncustomized = 1,
	/// <summary>The page was cached but has been customized.</summary>
	Customized = 2
}
