using System.Data.SqlClient;

namespace Microsoft.SharePoint.Deployment;

internal class FieldTemplateObjectHelper : ObjectHelper
{
	protected FieldTemplateObjectHelper()
	{
	}

	public FieldTemplateObjectHelper(SPSite site, PersistentSqlSession sqlSession)
		: base(site, sqlSession)
	{
	}

	public override void RetrieveData(ExportObject exportObject)
	{
		exportObject.Type = typeof(DeploymentFieldTemplate);
	}

	protected override SqlCommand GetNextBatchQuery()
	{
		return null;
	}
}
