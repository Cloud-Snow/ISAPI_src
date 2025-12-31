namespace Microsoft.Office.Server.Search.Connector;

public enum ErrorCode : uint
{
	/// <summary />
	NONE = 0u,
	/// <summary />
	PRTH_E_BAD_REQUEST = 2147750408u,
	/// <summary />
	PRTH_E_ACCESS_DENIED = 2147750405u,
	/// <summary />
	PRTH_E_OBJ_NOT_FOUND = 2147750401u,
	PRTH_E_CF_CRAWLERROR = 2147810577u,
	/// <summary />
	E_FAIL = 2147500037u,
	E_OUTOFMEMORY = 2147942414u,
	/// <summary />
	CONNECTOR_E_INVALID_URL = 4026531841u,
	/// <summary />
	CONNECTOR_E_INVALID_CREDENTIALS = 4026531842u,
	/// <summary />
	CONNECTOR_E_INVALID_COOKIES = 4026531843u,
	/// <summary />
	CONNECTOR_E_INVALID_CERTIFICATES = 4026531844u
}
