using System.ComponentModel;
using System.Globalization;
using System.Reflection;
using System.Security;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search;

internal class StringResourceManager
{
	private static SPResourceManager s_rmLocStrings;

	static StringResourceManager()
	{
		Assembly.GetExecutingAssembly();
		AssemblyName assemblyName = null;
		CASUtil.AllLocalFilesPathDiscoveryFileIOPermission.Assert();
		try
		{
			assemblyName = Assembly.GetExecutingAssembly().GetName();
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		assemblyName.Name = "Microsoft.Office.Server.Search";
		AssemblyName assemblyName2 = new AssemblyName();
		assemblyName2.Name = assemblyName.Name + ".Intl";
		assemblyName2.Version = assemblyName.Version;
		assemblyName2.SetPublicKey(assemblyName.GetPublicKey());
		assemblyName2.CultureInfo = CultureInfo.InvariantCulture;
		Assembly assembly = Assembly.Load(assemblyName2);
		s_rmLocStrings = new SPResourceManager(assemblyName.Name, assembly);
	}

	private StringResourceManager()
	{
	}

	public static string GetString(Microsoft.Office.Server.Search.LocStringId lsid)
	{
		return GetStringWithCultureInfo(lsid, null);
	}

	public static string GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId lsid)
	{
		return GetStringWithCultureInfo(lsid, CultureInfo.InvariantCulture);
	}

	public static string GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId lsid, CultureInfo ci)
	{
		return GetStringByStringIdWithCultureInfo(ConvertLocStringIdToStringFast(lsid), ci);
	}

	public static string GetStringByStringId(string strId)
	{
		return GetStringByStringIdWithCultureInfo(strId, null);
	}

	internal static string GetStringByStringIdWithCultureInfo(string strId, CultureInfo ci)
	{
		string text = null;
		if (ci != null)
		{
			return s_rmLocStrings.GetString(strId, ci);
		}
		return s_rmLocStrings.GetString(strId);
	}

	private static string ConvertLocStringIdToStringFast(Microsoft.Office.Server.Search.LocStringId lsid)
	{
		if ((int)lsid < Microsoft.Office.Server.Search.LocStringIdLookupTable.Values.GetLowerBound(0) || (int)lsid > Microsoft.Office.Server.Search.LocStringIdLookupTable.Values.GetUpperBound(0))
		{
			throw new InvalidEnumArgumentException("lsid", (int)lsid, typeof(Microsoft.Office.Server.Search.LocStringId));
		}
		return Microsoft.Office.Server.Search.LocStringIdLookupTable.Values[(int)lsid];
	}
}
