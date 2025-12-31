using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of changes for a group of users.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileChangeDictionary : Dictionary<long, UserProfileChangeCollection>
{
	internal UserProfileChangeDictionary()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeDictionary" /> class.</summary>
	/// <param name="info">The SerializationInfo object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The StreamingContext object that contains contextual information about the source or destination.</param>
	protected UserProfileChangeDictionary(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
