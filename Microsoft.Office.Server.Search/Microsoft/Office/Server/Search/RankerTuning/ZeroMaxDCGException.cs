namespace Microsoft.Office.Server.Search.RankerTuning;

internal class ZeroMaxDCGException : Microsoft.Office.Server.Search.RankerTuning.CrankException
{
	internal ZeroMaxDCGException(string msg)
		: base(msg)
	{
	}
}
