using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Maps a member of an enumeration to a <see cref="T:System.String" /> choice value for a Choice or MultiChoice type field on a Windows SharePoint Services "14" list.</summary>
[AttributeUsage(AttributeTargets.Field, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ChoiceAttribute : DataAttribute
{
	/// <summary>Gets or sets the choice value that is mapped to the enumeration value.</summary>
	/// <returns>An <see cref="T:System.String" /> that represents a choice value that is mapped to the enumeration value.</returns>
	public string Value { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ChoiceAttribute" /> class.</summary>
	public ChoiceAttribute()
	{
	}
}
