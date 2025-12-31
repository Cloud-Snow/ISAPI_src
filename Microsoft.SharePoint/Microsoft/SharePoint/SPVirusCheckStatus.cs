using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[SubsetCallableType]
public enum SPVirusCheckStatus : byte
{
	Clean,
	Infected,
	InfectedCleanable,
	Cleaned,
	CleanFailed,
	Deleted,
	Timeout
}
