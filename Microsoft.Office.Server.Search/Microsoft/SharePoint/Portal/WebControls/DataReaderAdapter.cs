using System.Data;
using System.Data.Common;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DataReaderAdapter : DbDataAdapter
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dataTable"></param>
	/// <param name="dataReader"></param>
	public int FillFromReader(DataTable dataTable, IDataReader dataReader)
	{
		return Fill(dataTable, dataReader);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DataReaderAdapter()
	{
	}
}
