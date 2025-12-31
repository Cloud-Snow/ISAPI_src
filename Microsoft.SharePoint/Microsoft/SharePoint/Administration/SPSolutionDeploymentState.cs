namespace Microsoft.SharePoint.Administration;

/// <summary>Contains values that indicate the deployment status of the solution. </summary>
public enum SPSolutionDeploymentState
{
	/// <summary>The solution is not deployed. </summary>
	NotDeployed,
	/// <summary>The solution is deployed and its assemblies are installed into the global assembly cache. </summary>
	GlobalDeployed,
	/// <summary>The solution is deployed and its assemblies are in the web application's bin directory. </summary>
	WebApplicationDeployed,
	/// <summary>The solution is deployed and has assemblies installed in both the bin directory and the global assembly cache.</summary>
	GlobalAndWebApplicationDeployed
}
