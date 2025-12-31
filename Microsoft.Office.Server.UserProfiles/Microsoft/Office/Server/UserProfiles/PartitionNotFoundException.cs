using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class PartitionNotFoundException : UserProfileApplicationNotAvailableException
{
	public PartitionNotFoundException()
	{
	}

	public PartitionNotFoundException(string message)
		: base(message)
	{
	}

	public PartitionNotFoundException(Guid partitionId)
		: base(string.Format(CultureInfo.CurrentCulture, "Profile database does not contain partition [Id={0}].", new object[1] { partitionId }))
	{
	}

	public PartitionNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	protected PartitionNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
