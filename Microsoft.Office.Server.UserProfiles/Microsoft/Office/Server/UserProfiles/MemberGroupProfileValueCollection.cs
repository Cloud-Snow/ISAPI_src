using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains group properties for a <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> object.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class MemberGroupProfileValueCollection : ProfileValueCollectionBase
{
	internal MemberGroupProfileValueCollection(MemberGroup profile, string propertyName)
		: base(profile, profile.Properties.GetPropertyByName(propertyName))
	{
		profile.InitProfileValueCollection(this, propertyName);
	}

	protected override void CheckUpdatePermissions()
	{
		throw new NotImplementedException();
	}
}
