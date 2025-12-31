using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal interface IProfilePropertyService
{
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetProfileProperties")]
	Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetProfileProperties();
}
