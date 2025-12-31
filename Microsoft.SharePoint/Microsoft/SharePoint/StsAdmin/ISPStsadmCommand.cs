using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.StsAdmin;

/// <summary>Adds new command-line operations and new functionality to the STSADM.EXE utility.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPStsadmCommand
{
	/// <summary>Executes the specified operation. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that can be used to signal the result of the operation. For proper operation with STSADM, use the following rules when implementing.Return 0 for success.Return <see cref="F:Microsoft.SharePoint.StsAdmin.ErrorCodes.GeneralError" /> (-1) for any error other than syntax. Return <see cref="F:Microsoft.SharePoint.StsAdmin.ErrorCodes.SyntaxError" /> (-2) for a syntax error. When 0 is returned, STSADM streams <paramref name="output" />, if it is not null, to the console. When <see cref="F:Microsoft.SharePoint.StsAdmin.ErrorCodes.SyntaxError" /> is returned, STSADM calls <see cref="M:Microsoft.SharePoint.StsAdmin.ISPStsadmCommand.GetHelpMessage(System.String)" /> and its return value is streamed to the console, and it streams <paramref name="output" />, if it is not null, to stderr (standard error). To obtain the content of stderr in managed code, use <see cref="P:System.Console.Error" />. When any other value is returned, STSADM streams <paramref name="output" />, if it is not null, to stderr.</returns>
	/// <param name="command">The name of the custom operation.</param>
	/// <param name="keyValues">The parameters, if any, that are added to the command line. </param>
	/// <param name="output">An output string, if needed. </param>
	int Run(string command, StringDictionary keyValues, out string output);

	/// <summary>Gets a remark about the syntax of the specified custom operation. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a description of the syntax of the operation <paramref name="command" />. </returns>
	/// <param name="command">The operation about which help is sought.</param>
	string GetHelpMessage(string command);
}
