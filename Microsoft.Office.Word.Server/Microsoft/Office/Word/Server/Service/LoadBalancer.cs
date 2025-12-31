using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>For internal use only. Represents the load balancer used to distribute conversions between multiple back-end application servers.</summary>
[Guid("33DE9688-E34D-4DA0-B68F-48185FE0EAB5")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LoadBalancer : Microsoft.Office.ConversionServices.Service.LoadBalancer
{
	/// <summary>For internal use only.</summary>
	public LoadBalancer()
	{
	}

	internal LoadBalancer(Uri serviceAddress)
		: base(serviceAddress)
	{
	}
}
