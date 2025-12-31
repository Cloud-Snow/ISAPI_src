namespace Microsoft.Office.Server.Search.RankerTuning;

internal class FieldLengthTooShortException : Microsoft.Office.Server.Search.RankerTuning.CoffinInconsistentDataException
{
	internal FieldLengthTooShortException(string msg)
		: base(msg)
	{
	}
}
