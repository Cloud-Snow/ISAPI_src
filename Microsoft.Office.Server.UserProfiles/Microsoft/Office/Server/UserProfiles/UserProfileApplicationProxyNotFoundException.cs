using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class UserProfileApplicationProxyNotFoundException : UserProfileApplicationNotAvailableException
{
	public UserProfileApplicationProxyNotFoundException()
	{
	}

	public UserProfileApplicationProxyNotFoundException(string message)
		: base(message)
	{
	}

	public UserProfileApplicationProxyNotFoundException(Guid applicationId)
		: base(string.Format(CultureInfo.CurrentCulture, "Farm does not contain user profile application proxy for application [Id={0}].", new object[1] { applicationId }))
	{
	}

	public UserProfileApplicationProxyNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected UserProfileApplicationProxyNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
