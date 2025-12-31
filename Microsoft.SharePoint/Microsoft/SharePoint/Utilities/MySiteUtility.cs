using System;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Utilities;

internal sealed class MySiteUtility
{
	private enum MySiteInformationType
	{
		MySiteTitle,
		MySiteHostUrl,
		MySiteDocumentLibraryUrl,
		MySiteDocumentLibrary
	}

	internal static SPList GetMySiteDocumentLibrary()
	{
		SPList result = null;
		object[] mySiteInformation = GetMySiteInformation(MySiteInformationType.MySiteDocumentLibrary);
		if (mySiteInformation != null && mySiteInformation[3] != null)
		{
			result = (SPList)mySiteInformation[3];
		}
		return result;
	}

	internal static string GetMySiteHostUrl()
	{
		string result = string.Empty;
		object[] mySiteInformation = GetMySiteInformation(MySiteInformationType.MySiteHostUrl);
		if (mySiteInformation != null && mySiteInformation[1] != null)
		{
			result = mySiteInformation[1].ToString();
		}
		return result;
	}

	internal static bool GetOfficeGraphEnabled()
	{
		bool[] array = new bool[1];
		bool[] array2 = array;
		try
		{
			DelegateControl delegateControl = new DelegateControl();
			delegateControl.ControlId = "WopiMySiteInfoNode";
			delegateControl.CreateChildControlsInternal();
			delegateControl.CallFormSaveForChildren(array2);
		}
		catch (Exception)
		{
		}
		return array2[0];
	}

	private static object[] GetMySiteInformation(MySiteInformationType mySiteIncludeType)
	{
		object[] array = new object[(int)(mySiteIncludeType + 1)];
		try
		{
			DelegateControl delegateControl = new DelegateControl();
			delegateControl.ControlId = "WopiMySiteInfoNode";
			delegateControl.CreateChildControlsInternal();
			delegateControl.CallFormSaveForChildren(array);
		}
		catch (Exception)
		{
		}
		return array;
	}
}
