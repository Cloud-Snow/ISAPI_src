using System.Drawing;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IBarcodeGenerator
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="spListItem"></param>
	/// <param name="strValue"></param>
	/// <param name="imBarcode"></param>
	void GetBarcodeValueAndImage(SPListItem spListItem, out string strValue, out Image imBarcode);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="spListItem">This member is reserved for internal use and is not intended to be used directly from your code.</param>
	/// <param name="strValue"></param>
	Image GetBarcodeImage(SPListItem spListItem, ref string strValue);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="spSite"></param>
	Image GetSampleBarcodeImage(SPSite spSite);
}
