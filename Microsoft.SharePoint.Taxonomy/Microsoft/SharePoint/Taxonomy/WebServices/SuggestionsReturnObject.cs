using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SuggestionsReturnObject
{
	private List<SuggestionGroupReturnObject> groups;

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<SuggestionGroupReturnObject> Groups => groups;

	/// <param name="value"></param>
	public void ApplyGroups(List<SuggestionGroupReturnObject> value)
	{
		groups = value;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.SuggestionsReturnObject" /> object.</summary>
	public SuggestionsReturnObject()
	{
	}
}
