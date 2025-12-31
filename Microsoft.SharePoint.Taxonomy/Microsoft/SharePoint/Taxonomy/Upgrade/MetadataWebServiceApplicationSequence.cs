using System.Runtime.InteropServices;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Taxonomy.Upgrade;

[Guid("6E1C9830-02C2-4d54-B843-8451F3890669")]
[TargetUpgradableObject(typeof(MetadataWebServiceApplication))]
internal sealed class MetadataWebServiceApplicationSequence : SPSequence
{
	private MetadataWebServiceApplication serviceApp;

	public override bool PlaceHolderSequence => true;

	internal MetadataWebServiceApplication metadataApplication
	{
		get
		{
			if (serviceApp == null)
			{
				serviceApp = base.UpgradableObject as MetadataWebServiceApplication;
			}
			return serviceApp;
		}
	}

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		base.HierarchyManager.AddNextLevelObject(metadataApplication, metadataApplication.Database);
	}
}
