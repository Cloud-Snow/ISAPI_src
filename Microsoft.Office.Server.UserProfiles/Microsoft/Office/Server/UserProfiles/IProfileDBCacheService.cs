using System.Collections.Generic;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal interface IProfileDBCacheService
{
	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.Cache.ConfigurationFault))]
	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.Cache.InputFault))]
	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.Cache.UnknownFault))]
	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.Cache.UserProfileFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetUserData")]
	Microsoft.Office.Server.UserProfiles.Cache.StreamedData<List<Microsoft.Office.Server.UserProfiles.Cache.UserData>> GetUserData(Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria);
}
