using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Defines methods for security trimming lists that contain social data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISocialSecurityTrimmer
{
	/// <summary>Security trims a list of URLs that represent pieces of social data.</summary>
	/// <param name="urls"></param>
	List<Uri> Trim(List<Uri> urls);

	/// <summary>Obtains custom information that can be used for security trimming.</summary>
	/// <param name="customProperties"></param>
	void Initialize(NameValueCollection customProperties);
}
