using System;
using System.Runtime.InteropServices;
using Microsoft.Ceres.DocParsing.External.Client;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.ParserProxy;

[ClassInterface(ClassInterfaceType.None)]
[ComVisible(true)]
[Guid("0FF1CE16-0045-0000-0000-000000000000")]
[ProgId("OSearch16.ParserProxy")]
internal class ParserProxy : MarshalByRefObject, IParserProxy
{
	public ulong Parse(string filePath, out string fileParsedContent, out string fileFormat, out string errorMessage)
	{
		ulong num = 0uL;
		fileParsedContent = string.Empty;
		fileFormat = string.Empty;
		errorMessage = string.Empty;
		try
		{
			Client client = new Client();
			ParsingClientConfiguration config = new ParsingClientConfiguration(180000);
			num = (ulong)client.Parse(filePath, config, out fileParsedContent, out fileFormat, out errorMessage);
			if (num != 0)
			{
				ulong num2 = num;
				num = ConvertErrorCode(num);
				ULS.SendTraceTag(6345238u, ULSCat.msoulscat_SEARCH_FilterDaemon, ULSTraceLevel.High, "ParserProxy::Parse: ErrorCode {0} Translated To 0x{1:X} ErrorMessage {2}", num2, num, errorMessage);
			}
		}
		catch (Exception ex)
		{
			errorMessage = ex.Message;
			num = 2147810848uL;
			ULS.SendTraceTag(6104732u, ULSCat.msoulscat_SEARCH_FilterDaemon, ULSTraceLevel.High, "ParserProxy::Parse: exception thrown : {0}", ex.Message);
		}
		return num;
	}

	internal ulong ConvertErrorCode(ulong ulErrorCode)
	{
		if ((long)ulErrorCode <= 303002L)
		{
			if ((long)ulErrorCode <= 301003L)
			{
				if ((long)ulErrorCode <= 300001L)
				{
					if ((long)ulErrorCode < 300000L)
					{
						goto IL_0273;
					}
					switch ((uint)(ulErrorCode - 300000))
					{
					case 0u:
					case 1u:
						goto IL_01cb;
					}
				}
				if ((long)ulErrorCode <= 301003L && (long)ulErrorCode >= 301001L)
				{
					switch ((uint)(ulErrorCode - 301001))
					{
					case 0u:
						break;
					case 1u:
						return 327457uL;
					case 2u:
						return 327456uL;
					default:
						goto IL_0273;
					}
					goto IL_01cb;
				}
			}
			else
			{
				if ((long)ulErrorCode <= 302002L)
				{
					if ((long)ulErrorCode < 302001L)
					{
						goto IL_0273;
					}
					switch ((uint)(ulErrorCode - 302001))
					{
					case 0u:
						return 2147810850uL;
					case 1u:
						return 2147810879uL;
					}
				}
				if ((long)ulErrorCode <= 303002L && (long)ulErrorCode >= 303001L)
				{
					switch ((uint)(ulErrorCode - 303001))
					{
					case 0u:
					case 1u:
						return 2147810848uL;
					}
				}
			}
		}
		else if ((long)ulErrorCode <= 306009L)
		{
			if ((long)ulErrorCode <= 304004L)
			{
				if ((long)ulErrorCode < 304001L)
				{
					goto IL_0273;
				}
				switch ((uint)(ulErrorCode - 304001))
				{
				case 0u:
					return 2147810875uL;
				case 1u:
					return 2147810848uL;
				case 2u:
					return 2147810848uL;
				case 3u:
					return 2147810853uL;
				}
			}
			if ((long)ulErrorCode <= 306009L && (long)ulErrorCode >= 306001L)
			{
				switch ((uint)(ulErrorCode - 306001))
				{
				case 0u:
					return 2147810863uL;
				case 1u:
					return 2147810864uL;
				case 2u:
					return 2147810865uL;
				case 3u:
					return 2147810866uL;
				case 4u:
					return 2147810867uL;
				case 5u:
					return 2147810868uL;
				case 6u:
					return 2147810869uL;
				case 7u:
					return 2147810870uL;
				case 8u:
					return 2147810871uL;
				}
			}
		}
		else
		{
			if ((long)ulErrorCode <= 308004L)
			{
				if ((long)ulErrorCode < 308002L)
				{
					goto IL_0273;
				}
				switch ((uint)(ulErrorCode - 308002))
				{
				case 0u:
					return 327458uL;
				case 1u:
					return 327462uL;
				case 2u:
					return 327472uL;
				}
			}
			if ((long)ulErrorCode <= 309003L && (long)ulErrorCode >= 309001L)
			{
				switch ((uint)(ulErrorCode - 309001))
				{
				case 0u:
					return 327459uL;
				case 2u:
					return 327463uL;
				}
			}
		}
		goto IL_0273;
		IL_01cb:
		return 2147810848uL;
		IL_0273:
		ULS.SendTraceTag(6564044u, ULSCat.msoulscat_SEARCH_FilterDaemon, ULSTraceLevel.High, "ParserProxy::ConvertErrorCode: unrecognised error : {0}", ulErrorCode);
		return 2147810848uL;
	}
}
