using System;

namespace Microsoft.Office.Server.Diagnostics.ULSEventTemplates;

internal sealed class ULSEvent_Dssssiiisi : ULSEvent
{
	public ULSEvent_Dssssiiisi(uint value)
		: base(value)
	{
	}

	public void Send(DateTime DateTime0, string string1, string string2, string string3, string string4, int int5, int int6, int int7, string string8, int int9)
	{
		Send((object)DateTime0, (object)string1, (object)string2, (object)string3, (object)string4, (object)int5, (object)int6, (object)int7, (object)string8, (object)int9);
	}
}
