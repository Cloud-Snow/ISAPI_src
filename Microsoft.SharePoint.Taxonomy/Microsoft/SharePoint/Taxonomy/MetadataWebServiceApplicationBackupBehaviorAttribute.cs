using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

internal sealed class MetadataWebServiceApplicationBackupBehaviorAttribute : IisWebServiceApplicationBackupBehaviorAttribute
{
	internal MetadataWebServiceApplicationBackupBehaviorAttribute()
	{
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		CommonUtilities.ConfirmNotNull(args, "args");
		MetadataWebServiceApplication metadataWebServiceApplication = base.ServiceApplication as MetadataWebServiceApplication;
		if (metadataWebServiceApplication != null)
		{
			bool isFarmSelected = args.Self.IsFarmSelected;
			metadataWebServiceApplication.DatabaseMapper.LogRestore(isFarmSelected);
		}
		return true;
	}
}
