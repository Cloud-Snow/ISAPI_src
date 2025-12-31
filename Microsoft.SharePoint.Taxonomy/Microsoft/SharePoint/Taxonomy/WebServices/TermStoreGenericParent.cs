using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

/// <summary>Represents the parent of a generic term store object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TermStoreGenericParent
{
	private string parentId;

	private string parentName;

	private List<TermStoreGenericObject> children;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string PId
	{
		get
		{
			return parentId;
		}
		set
		{
			parentId = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string PN
	{
		get
		{
			return parentName;
		}
		set
		{
			parentName = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	public List<TermStoreGenericObject> Ch
	{
		get
		{
			if (children == null)
			{
				children = new List<TermStoreGenericObject>();
			}
			return children;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.TermStoreGenericParent" /> object.</summary>
	public TermStoreGenericParent()
	{
	}

	/// <param name="childCollection"></param>
	public void AddChildCollection(List<TermStoreGenericObject> childCollection)
	{
		children = childCollection;
	}
}
