using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Provides a method for trapping the event when a list receives an e-mail message.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPEmailEventReceiver
{
	/// <summary>Occurs after an e-mail message has arrived.</summary>
	/// <param name="list"></param>
	/// <param name="emailMessage">An <see cref="T:Microsoft.SharePoint.Utilities.SPEmailMessage" /> object representing the e-mail message.</param>
	/// <param name="receiverData">A string containing data about the e-mail message.</param>
	public virtual void EmailReceived(SPList list, SPEmailMessage emailMessage, string receiverData)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPEmailEventReceiver" /> class.</summary>
	public SPEmailEventReceiver()
	{
	}
}
