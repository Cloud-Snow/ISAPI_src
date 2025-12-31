using System.Data;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SiteDataResults
{
	private DataTable data;

	private bool partial;

	/// <returns>Returns 
	/// <see cref="T:System.Data.DataTable" />
	/// .</returns>
	public DataTable Data
	{
		get
		{
			return data;
		}
		set
		{
			data = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool Partial
	{
		get
		{
			return partial;
		}
		set
		{
			partial = value;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.SiteDataResults" /> object.</summary>
	/// <param name="value"></param>
	/// <param name="isPartial"></param>
	public SiteDataResults(DataTable value, bool isPartial)
	{
		data = value;
		partial = isPartial;
	}
}
