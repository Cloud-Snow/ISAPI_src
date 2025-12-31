using System.Collections;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public interface IReportingQuery
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="site"></param>
	/// <param name="query"></param>
	object[][,] RetrieveData(SPSite site, Hashtable query);
}
