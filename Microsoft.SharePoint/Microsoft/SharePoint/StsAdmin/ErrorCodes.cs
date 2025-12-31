namespace Microsoft.SharePoint.StsAdmin;

/// <summary>Specifies the type of error that occurred during an operation of STSADM.EXE.</summary>
public enum ErrorCodes
{
	NoError = 0,
	/// <summary>A non-syntax error.</summary>
	GeneralError = -1,
	/// <summary>A syntax error.</summary>
	SyntaxError = -2
}
