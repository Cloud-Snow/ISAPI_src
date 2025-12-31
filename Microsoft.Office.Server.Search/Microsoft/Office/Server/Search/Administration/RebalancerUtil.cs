using System;
using System.IO;
using System.ServiceModel;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal static class RebalancerUtil
{
	public static int GetPropertyWriteDefaultIfNotFound(SearchServiceApplication ssa, string propertyName, int defaultValue)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("SearchServiceApplication 'ssa' is null.");
		}
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentException("String 'propertyName' is null or empty.");
		}
		int result = defaultValue;
		try
		{
			object property = ssa.GetProperty(propertyName);
			if (property != null)
			{
				int result2 = 0;
				if (int.TryParse(property.ToString(), out result2))
				{
					result = result2;
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is FileNotFoundException || (ex is FaultException<ExceptionDetail> && ((FaultException<ExceptionDetail>)ex).Detail.Type.Contains(typeof(FileNotFoundException).Name)))
			{
				ULS.SendTraceTag(1955725u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Property {0} does not exist.  Will create property with default value '{1}'.  Exception: '{2}'", propertyName, defaultValue, ex.ToString());
				try
				{
					ssa.SetProperty(propertyName, defaultValue);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1955726u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SetProperty for property {0} failed with exception '{1}'", propertyName, ex2.ToString());
				}
			}
			else
			{
				ULS.SendTraceTag(1955727u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetProperty failed with exception '{0}'", ex.ToString());
			}
		}
		return result;
	}
}
