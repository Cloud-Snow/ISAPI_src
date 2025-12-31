using System.Collections;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public interface IReportingInjection
{
	byte[] InjectData(byte[] templateData, object[][,] data, Hashtable parameters);
}
