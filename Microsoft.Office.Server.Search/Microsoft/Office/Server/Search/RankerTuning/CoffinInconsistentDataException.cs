namespace Microsoft.Office.Server.Search.RankerTuning;

internal class CoffinInconsistentDataException : Microsoft.Office.Server.Search.RankerTuning.CoffinException
{
	internal CoffinInconsistentDataException(string msg)
		: base(msg)
	{
	}
}
