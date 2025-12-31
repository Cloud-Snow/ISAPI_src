using System.Collections;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a collection of System.Web.IDataSource interfaces.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DataSourceCollection : CollectionBase
{
	/// <summary>Gets the data source at the specified index.</summary>
	/// <returns>A System.Web.IDataSource interface.</returns>
	/// <param name="index">A 32-bit signed integer that specifies the index of the desired data source.</param>
	public IDataSource this[int index] => (IDataSource)base.List[index];

	/// <summary>Adds a data source to the collection.</summary>
	/// <param name="item">A System.Web.IDataSource interface.</param>
	public int Add(IDataSource item)
	{
		return base.List.Add(item);
	}

	/// <summary>Initializes a new instance of the data source collection.</summary>
	public DataSourceCollection()
	{
	}
}
