namespace Microsoft.Office.Server.Search.RankerTuning;

internal class FieldLengthMissingException : Microsoft.Office.Server.Search.RankerTuning.CoffinInconsistentDataException
{
	internal FieldLengthMissingException(string msg)
		: base(msg)
	{
	}
}
