namespace Microsoft.SharePoint.Administration;

/// <summary> Provides values to specify the type of deployment operation.</summary>
public enum SPSolutionDeploymentJobType
{
	/// <summary> Specifies that the deployment operation is for a site deployment.</summary>
	Deploy,
	/// <summary> Specifies that the deployment operation is to retract a previous site deployment.</summary>
	Retract,
	/// <summary> Specifies that the deployment operation is to upgrade a previous site deployment.</summary>
	Upgrade
}
