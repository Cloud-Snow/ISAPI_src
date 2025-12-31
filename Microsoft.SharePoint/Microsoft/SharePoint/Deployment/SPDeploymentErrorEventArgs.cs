using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Encapsulates data for error events that occur during the deployment operation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDeploymentErrorEventArgs : EventArgs
{
	private SPDeploymentErrorType m_errorType;

	private SPDeploymentObject m_deployObject;

	private string m_errorMessage;

	private string m_recommendation;

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentErrorType" /> value that specifies the type of error.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentErrorType" /> value.</returns>
	public SPDeploymentErrorType ErrorType => m_errorType;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> that caused the error.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> object.</returns>
	public SPDeploymentObject DeploymentObject => m_deployObject;

	/// <summary>Gets a string that represents the error message for the specified error.</summary>
	/// <returns>Returns the string representation of the error message.</returns>
	public string ErrorMessage => m_errorMessage;

	/// <summary>Gets a string that represents the recommended action for the specified error.</summary>
	/// <returns>Returns the string representation of the recommended action.</returns>
	public string Recommendation => m_recommendation;

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentErrorEventArgs" /> class and provides error and deployment object data.</summary>
	/// <param name="errorType">Specifies the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentErrorType" /> value.</param>
	/// <param name="deployObject">Specifies the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> that caused the error.</param>
	/// <param name="errorMessage">Provides the message that is associated with the error.</param>
	/// <param name="recommendation">Provides the reocmmended action for the specified error.</param>
	public SPDeploymentErrorEventArgs(SPDeploymentErrorType errorType, SPDeploymentObject deployObject, string errorMessage, string recommendation)
	{
		m_errorType = errorType;
		m_deployObject = deployObject;
		m_errorMessage = errorMessage;
		m_recommendation = recommendation;
	}
}
