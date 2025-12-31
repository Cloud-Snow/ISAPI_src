using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TermLanguageSpecificInfo
{
	private string lcid;

	private string description;

	private string labels;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Lc
	{
		get
		{
			return lcid;
		}
		set
		{
			lcid = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Ds
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Ln
	{
		get
		{
			return labels;
		}
		set
		{
			labels = value;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.TermLanguageSpecificInfo" /> object.</summary>
	public TermLanguageSpecificInfo()
	{
	}
}
