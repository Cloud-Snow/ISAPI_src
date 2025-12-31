using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("This retention action is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HoldingZoneExpirationAction : IExpirationAction
{
	private const string strNamespace = "Microsoft.Office.RecordsManagement.RecordsRepository";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string strPolicyId = "Microsoft.Office.RecordsManagement.RecordsRepository.HoldingZoneExpirationAction";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public HoldingZoneExpirationAction()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item"></param>
	/// <param name="parametersData"></param>
	/// <param name="expiredDate"></param>
	public void OnExpiration(SPListItem item, XmlNode parametersData, DateTime expiredDate)
	{
		throw new NotImplementedException();
	}
}
