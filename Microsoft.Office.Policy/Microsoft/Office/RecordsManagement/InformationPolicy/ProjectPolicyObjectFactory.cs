using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

[ClientCallableObjectFactory(ServerTypeId = "F16EFCDA-9E47-40b2-9BCA-6B704946AC6E")]
internal sealed class ProjectPolicyObjectFactory : ClientCallableObjectFactory
{
	public override object GetObjectById(string objectId)
	{
		CommonUtilities.ConfirmNotNull(objectId, "objectId");
		ProjectPolicy result = null;
		SPContentTypeId id = new SPContentTypeId(objectId);
		SPContentType sPContentType = SPContext.Current.Site.RootWeb.ContentTypes[id];
		if (sPContentType != null)
		{
			result = ProjectPolicy.GetProjectPolicy(sPContentType);
		}
		return result;
	}

	internal static string GetCanonicalId(ProjectPolicy projectPolicy)
	{
		return projectPolicy.ContentTypeId.ToString();
	}
}
