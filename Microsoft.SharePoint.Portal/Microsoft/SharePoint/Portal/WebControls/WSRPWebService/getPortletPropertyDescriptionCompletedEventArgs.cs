using System;
using System.ComponentModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[HostProtection(SecurityAction.LinkDemand, SharedState = true)]
[HostProtection(SecurityAction.LinkDemand, SharedState = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class getPortletPropertyDescriptionCompletedEventArgs : AsyncCompletedEventArgs
{
	private object[] results;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PortletPropertyDescriptionResponse Result
	{
		get
		{
			RaiseExceptionIfNecessary();
			return (PortletPropertyDescriptionResponse)results[0];
		}
	}

	internal getPortletPropertyDescriptionCompletedEventArgs(object[] results, Exception exception, bool cancelled, object userState)
		: base(exception, cancelled, userState)
	{
		this.results = results;
	}
}
