namespace Microsoft.Office.Server.Diagnostics.ULSEventTemplates;

internal sealed class ULSEvent_sssiiisi : ULSEvent
{
	public ULSEvent_sssiiisi(uint value)
		: base(value)
	{
	}

	public void Send(string string0, string string1, string string2, int int3, int int4, int int5, string string6, int int7)
	{
		Send((object)string0, (object)string1, (object)string2, (object)int3, (object)int4, (object)int5, (object)string6, (object)int7);
	}
}
