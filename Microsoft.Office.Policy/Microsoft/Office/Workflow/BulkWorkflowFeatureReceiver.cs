using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Workflow;

/// <summary>A feature receiver that is used to install bulk workflow task editing capability in the workflow.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class BulkWorkflowFeatureReceiver : SPFeatureReceiver
{
	/// <summary>Executes when a feature is activated on a particular object.</summary>
	/// <param name="properties">A collection of properties that relate to a feature installation. Contains items such as instance identifier (ID), feature definition, parent object, and other properties.</param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties != null)
		{
			SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
			if (!(sPWebApplication is SPAdministrationWebApplication))
			{
				PolicyConfigService.EnsureJobDefinitionDefaultSchedule(sPWebApplication, "BulkWorkflow");
			}
		}
	}

	/// <summary>Executes when a feature is deactivated on a particular object.</summary>
	/// <param name="properties">A collection of properties that relate to a feature installation. Contains items such as instance identifier (ID), feature definition, parent object, and other properties.</param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		BulkWorkflowWIJD value = sPWebApplication.JobDefinitions.GetValue<BulkWorkflowWIJD>(BulkWorkflowWIJD.BulkWorkflowJobName);
		if (value != null)
		{
			value.Delete();
		}
	}

	/// <summary>Executes when a feature is installed on a particular object.</summary>
	/// <param name="properties">A collection of properties that relate to a feature installation. Contains items such as instance identifier (ID), feature definition, parent object, and other properties.</param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Executes when a feature is uninstalled on a particular object.</summary>
	/// <param name="properties">A collection of properties that relate to a feature installation. Contains items such as instance identifier (ID), feature definition, parent object, and other properties. </param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Initializes a new instance of the BulkWorkflowFeatureReceiver class.</summary>
	public BulkWorkflowFeatureReceiver()
	{
	}
}
