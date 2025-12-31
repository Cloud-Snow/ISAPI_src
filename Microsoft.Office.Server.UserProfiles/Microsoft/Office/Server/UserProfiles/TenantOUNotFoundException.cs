using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class TenantOUNotFoundException : UserProfileApplicationNotAvailableException
{
	public TenantOUNotFoundException()
	{
	}

	public TenantOUNotFoundException(string OU)
		: base(string.Format(CultureInfo.CurrentCulture, "Profile database does not contain OU [Id={0}].", new object[1] { OU }))
	{
	}

	public TenantOUNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected TenantOUNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
