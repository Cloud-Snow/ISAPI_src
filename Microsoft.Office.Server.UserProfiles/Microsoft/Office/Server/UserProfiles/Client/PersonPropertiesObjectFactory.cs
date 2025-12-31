using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles.Client;

[ClientCallableObjectFactory(ServerTypeId = "384AF738-11EE-4E02-A3B2-AF632D4105E5")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class PersonPropertiesObjectFactory : ClientCallableObjectFactory
{
	private const string KEY_PERSON = "personproperties:";

	public override object GetObjectById(string objectId)
	{
		try
		{
			if (objectId == null)
			{
				throw new ArgumentNullException("objectId");
			}
			if (objectId.StartsWith("personproperties:", StringComparison.Ordinal))
			{
				string accountName = objectId.Substring("personproperties:".Length);
				PeopleManager peopleManager = new PeopleManager();
				return peopleManager.GetPropertiesFor(accountName);
			}
			return null;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480227u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonPropertiesObjectFactory.GetObjectById:Exception:{0}", ex.ToString());
			throw;
		}
	}

	public static string GetPersonPropertiesCanonicalId(PersonProperties person)
	{
		try
		{
			if (person == null)
			{
				throw new ArgumentNullException("person");
			}
			return "personproperties:" + person.AccountName;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2480256u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonPropertiesObjectFactory.GetPersonPropertiesCanonicalId:Exception:{0}", ex.ToString());
			throw;
		}
	}
}
