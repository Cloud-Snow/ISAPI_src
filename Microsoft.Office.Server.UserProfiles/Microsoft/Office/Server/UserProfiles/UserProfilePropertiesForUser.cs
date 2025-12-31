using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "1ADD223C-FF83-471f-8E55-519FE8A0CA31")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class UserProfilePropertiesForUser
{
	private string[] m_propertyNames;

	[ClientCallable]
	public string AccountName { get; set; }

	[ClientCallable]
	public UserProfilePropertiesForUser(string accountName, string[] propertyNames)
	{
		AccountName = accountName;
		m_propertyNames = propertyNames;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public string[] GetPropertyNames()
	{
		return m_propertyNames;
	}
}
