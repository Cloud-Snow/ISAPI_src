using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MatchesReturnObject
{
	private List<MatchReturnObject> matches;

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<MatchReturnObject> Matches => matches;

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.MatchesReturnObject" /> object.</summary>
	/// <param name="value"></param>
	public void ApplyMatches(List<MatchReturnObject> value)
	{
		matches = value;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.MatchesReturnObject" /> object.</summary>
	public MatchesReturnObject()
	{
	}
}
