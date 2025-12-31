using System.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.ServiceInfrastructure.Runtime.EnvironmentAdapters;
using Microsoft.Office.Web.Common;
using Microsoft.Office.Web.Environment.Sharepoint;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class AssertAdapter : IAssertAdapter
{
	internal AssertAdapter()
	{
	}

	void IAssertAdapter.DebugAssertTag(uint tag, LogCategory category, bool condition, string formatString, params object[] data)
	{
	}

	void IAssertAdapter.DebugAssertTag(uint tag, LogCategory category, bool condition, string message)
	{
	}

	void IAssertAdapter.ShipAssertTag(uint tag, LogCategory category, bool condition, string formatString, params object[] data)
	{
	}

	void IAssertAdapter.ShipAssertTag(uint tag, LogCategory category, bool condition, string message)
	{
		ULS.ShipAssertTag(tag, UlsMapping.LogCategoryToUlsCategory(category), condition, message);
	}

	void IAssertAdapter.ShipAssertTagRemoteProcess(Process process, uint nativeThreadId, uint tag, LogCategory category, string formatString, params object[] data)
	{
		ULS.ShipAssertTagRemoteProcess(process, nativeThreadId, tag, UlsMapping.LogCategoryToUlsCategory(category), formatString, data);
	}
}
