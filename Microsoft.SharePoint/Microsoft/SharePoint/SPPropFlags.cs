namespace Microsoft.SharePoint;

internal static class SPPropFlags
{
	public const long V_WEBS_TEMPLATE_NEWWEB = 0L;

	public const long V_WEBS_CONFIG_NEWWEB = -1L;

	public const long V_WEBS_CONFIG_DEFAULT = 0L;

	public const long V_WEBS_CONFIG_BLANK = 1L;

	public const long V_WEBS_PENDINGVISUALUPGRADE = 128L;

	public const long V_WEBS_TEMPLATEMYSITE = 21L;

	public const long V_WEBS_TEMPLATEMYSITE_HOST = 54L;

	public const long V_DEL_RECURSING = 1L;

	public const long V_DEL_FORCEDELETE = 2L;

	public const long V_DEL_DELETESITE = 4L;

	public const long V_DEL_ORPHANDELETE = 8L;

	public const long VDUPD_PURGE_OLD_DATA = 1L;

	public const long VLVUP_ADD_PERSONAL_LIST_VIEW = 1L;

	public const long VLVUP_ADD_PERSONAL_SMARTPAGE_VIEW = 2L;

	public const long VLVUP_ADD_SHARED_LIST_VIEW = 4L;

	public const long VLVUP_ADD_SHARED_SMARTPAGE_VIEW = 8L;

	public const long VLVUP_EDIT_PERSONAL_LIST_VIEW = 16L;

	public const long VLVUP_EDIT_PERSONAL_SMARTPAGE_VIEW = 32L;

	public const long VLVUP_EDIT_SHARED_LIST_VIEW = 64L;

	public const long VLVUP_EDIT_SHARED_SMARTPAGE_VIEW = 128L;

	public const long V_DOCSTORE_FILE_TYPE = 0L;

	public const long V_DOCSTORE_DIR_TYPE = 1L;

	public const long V_DOCSTORE_WEB_TYPE = 2L;

	public const long V_DOCSTORE_BACKLINK_TYPE = 128L;

	public const long VPUTDOC_NONE = 0L;

	public const long VPUTDOC_EDIT = 1L;

	public const long VPUTDOC_OVERWRITE = 2L;

	public const long VPUTDOC_FAILIFREQUIREDCKOUT = 4L;

	public const long VPUTDOC_KEEPCHECKEDOUT = 8L;

	public const long VPUTDOC_CREATEDIR = 16L;

	public const long VPUTDOC_CHECKIN = 32L;

	public const long VPUTDOC_DISCARDSTREAMCHANGES = 64L;

	public const long VPUTDOC_THICKET = 128L;

	public const long VPUTDOC_LISTTHICKETS = 256L;

	public const long VPUTDOC_IGNOREPERM = 512L;

	public const long VPUTDOC_DEMOTE = 1024L;

	public const long VPUTDOC_ATTACHMENTSOP = 2048L;

	public const long VPUTDOC_FORCEVERSIONFORLOCK = 4096L;

	public const long VPUTDOC_MIGRATIONSEMANTICS = 8192L;

	public const long VPUTDOC_FORCEVERSIONS = 16384L;

	public const long VPUTDOC_APPLYTHEMESEMANTICS = 32768L;

	public const long VPUTDOC_PUBLISH = 65536L;

	public const long VPUTDOC_UPDATENOVERSION = 131072L;

	public const long VPUTDOC_UNPUBLISH = 262144L;

	public const long VPUTDOC_MANIFESTEMANTICS = 524288L;

	public const long VPUTDOC_SYSTEMUPDATE = 1048576L;

	public const long VPUTDOC_CHECKREQUIREDFIELDS = 2097152L;

	public const long VPUTDOC_ALWAYSRETURNCONTAININGLIST = 4194304L;

	public const long VPUTDOC_PRESERVEITEMVERSION = 8388608L;

	public const long VPUTDOC_AUTOCHECKIN = 16777216L;

	public const long VPUTDOC_KEEPCHECKEDOUTTOLOCAL = 33554432L;

	public const long VPUTDOC_DONTNEEDLINKSAFTERSAVE = 67108864L;

	public const long VPUTDOC_CHECKETAG = 134217728L;

	public const long VPUTDOC_AUTOCHECKOUTONINVALIDDATA = 268435456L;

	public const long VPUTDOC_SYNCUPDATE = 536870912L;

	public const long VPUTDOC_UPDATETHUMBNAILDEPENDENCY = 1073741824L;

	public const long VPUTDOC_SAFEWEBFILEUPDATE = 2147483648L;

	public const long VPUTDOC_BACKGROUNDSAVE = 4294967296L;

	public const long VPUTDOC_BYPASSMAXFILECHECK = 8589934592L;

	public const long VPUTDOC_BYPASSQUOTACHECK = 17179869184L;

	public const long VPUTDOC_BYPASSVIRUSSCAN = 34359738368L;

	public const long VPUTDOC_RECALCULATEHASH = 68719476736L;

	public const long VPUTDOC_PERSISTBITSINFO = 137438953472L;

	public const long VRENAMEDOC_NONE = 0L;

	public const long VRENAMEDOC_NOCHANGEALL = 1L;

	public const long VRENAMEDOC_CREATEDIR = 2L;

	public const long VRENAMEDOC_FINDBACKLINKS = 4L;

	public const long VRENAMEDOC_LISTTHICKETS = 8L;

	public const long VRENAMEDOC_PATCHPREFIX = 16L;

	public const long VRENAMEDOC_RENAMEWEB = 32L;

	public const long VRENAMEDOC_CANBEPARSED = 64L;

	public const long VRENAMEDOC_CANHAVELINKS = 128L;

	public const long VRENAMEDOC_RENAMEWEBDIR = 256L;

	public const long VRENAMEDOC_ALLOWFORMSOP = 512L;

	public const long VRENAMEDOC_CANVIEWDRAFT = 1024L;

	public const long VRENAMEDOC_ALLOWBROKENTHICKETS = 2048L;

	public const long VRENAMEDOC_REQUIREWEBFILEPERM = 4096L;

	public const long VRENAMEDOC_OVERWRITEIFNEWER = 8192L;

	public const long VRENAMEDOC_OVERRIDEAPPROVEPERM = 16384L;

	public const long VRENAMEDOC_REQUIREXSNFILEPERM = 32768L;

	public const long VRENAMEDOC_SENDALERTS = 65536L;

	public const long VRENAMEDOC_VALIDATEROWID = 131072L;

	public const long VRENAMEDOC_LONGLEAFNAMES256 = 262144L;

	public const long VRENAMEDOC_RECYCLEONOVERWRITE = 524288L;

	public const long V_SF_WRITELOCK = 1L;

	public const long V_SF_READLOCK = 2L;

	public const long V_SF_FOUNDATIONLOCK = 4L;

	public const long V_SF_DISKLOCK = 8L;

	public const long V_SF_BWLOCK = 16L;

	public const long V_SF_NONPAYMENTLOCK = 32L;

	public const long V_SF_VIOLATIONLOCK = 64L;

	public const long V_SF_DISKLOCKMSGSENT = 128L;

	public const long V_SF_BWLOCKMSGSENT = 256L;

	public const long V_SF_USERLOCKMSGSENT = 512L;

	public const long V_SF_DISKWARNINGSENT = 1024L;

	public const long V_SF_BWWARNINGSENT = 2048L;

	public const long V_SF_LARGESITE = 4096L;

	public const long V_SF_MAYHAVESITEALERTS = 32768L;

	public const long V_SF_TRIMAUDITLOG = 65536L;

	public const long V_SF_READONLYLOCK = 131072L;

	public const long V_SF_PRESCANNED = 262144L;

	public const long V_SF_USERACCOUNTRESTRICTION = 524288L;

	public const long V_SF_USERSOLUTIONACTIVATED = 1048576L;

	public const long V_SF_RESOURCEWARNSENT = 2097152L;

	public const long V_SF_RESOURCEMAXSENT = 4194304L;

	public const long V_SF_RESOURCEMAXLOCK = 8388608L;

	public const long V_SF_HASSITESCOPEDUSERCUSTOMACTIONS = 16777216L;

	public const long V_SF_UIVERSIONCONFIGURATIONENABLED = 33554432L;

	public const long V_SF_SHAREBYLINKENABLED = 67108864L;

	public const long V_SF_USERDEFINEDWORKFLOWSDISABLED = 268435456L;

	public const long V_SF_HTTPSHOSTHEADERSITEURLSCHEME = 536870912L;

	public const long V_SF_UNUSED = 1073741824L;

	public const long V_SF_SHAREBYEMAILENABLED = 2147483648L;

	public const long V_LIFECYCLE_FLAGS_UPGRADING = 4L;

	public const long V_LIFECYCLE_FLAGS_MAINTENANCEMODE = 32L;

	public const long V_LIFECYCLE_FLAGS_ARCHIVED = 64L;

	public const long V_LIFECYCLE_FLAGS_DATABASEREADONLY = 128L;

	public const long V_LIFECYCLE_FLAGS_HIDESTATUSBAR = 256L;

	public const long V_LIFECYCLE_FLAGS_SITEREADONLY = 512L;

	public const long V_LIFECYCLE_FLAGS_NEEDSB2BUPGRADE = 1024L;

	public const long V_LIFECYCLE_FLAGS_QUEUEDFORUPGRADE = 2048L;

	public const long V_LIFECYCLE_FLAGS_SCHEDULEDFORUPGRADE = 4096L;

	public const long VIEWFLAG_NONE = 0L;

	public const long VIEWFLAG_HTML = 1L;

	public const long VIEWFLAG_FPMODIFIED = 2L;

	public const long VIEWFLAG_TABULARVIEW = 4L;

	public const long VIEWFLAG_HIDDEN = 8L;

	public const long VIEWFLAG_LOCKWEB = 16L;

	public const long VIEWFLAG_READONLY = 32L;

	public const long VIEWFLAG_FAILIFEMPTY = 64L;

	public const long VIEWFLAG_FREEFORM = 128L;

	public const long VIEWFLAG_FILEDIALOG = 256L;

	public const long VIEWFLAG_FILEDIALOGTEMPLATES = 512L;

	public const long VIEWFLAG_AGGREGATIONVIEW = 1024L;

	public const long VIEWFLAG_GRID = 2048L;

	public const long VIEWFLAG_RECURSIVE = 4096L;

	public const long VIEWFLAG_RECURRENCE_RS = 8192L;

	public const long VIEWFLAG_MODTYPECONTRIBUTOR = 16384L;

	public const long VIEWFLAG_MODTYPEMODERATOR = 32768L;

	public const long VIEWFLAG_THREADED = 65536L;

	public const long VIEWFLAG_CHART = 131072L;

	public const long VIEWFLAG_PERSONAL = 262144L;

	public const long VIEWFLAG_CALENDAR = 524288L;

	public const long VIEWFLAG_DEFAULT = 1048576L;

	public const long VIEWFLAG_FILESONLY = 2097152L;

	public const long VIEWFLAG_ORDERED = 4194304L;

	public const long VIEWFLAG_MOBILE = 8388608L;

	public const long VIEWFLAG_MOBILEDEFAULT = 16777216L;

	public const long VIEWFLAG_HISTORY = 33554432L;

	public const long VIEWFLAG_GANTT = 67108864L;

	public const long VIEWFLAG_INCLUDEROOTFOLDER = 134217728L;

	public const long VIEWFLAG_CONTENTTYPEDEFAULT = 268435456L;

	public const long VIEWFLAG_MODTYPEHIDEUNAPPROVED = 536870912L;

	public const long VIEWFLAG_REQUIRESCLIENT = 1073741824L;

	public const long VIEWFLAG_UNKNOWN = 2147483648L;

	public const long VALIDATION_NONE = 0L;

	public const long VALIDATION_ETAG_NOTMATCH = 1L;

	public const long VALIDATION_TIME_LAST_MOD = 2L;

	public const long VCREATEDIR_FAIL_IF_THERE = 8L;

	public const long VCREATEDIR_NO_PROMOTE_TO_DOCLIB = 16L;

	public const long VCREATEDIR_THICKET = 32L;

	public const long VCREATEDIR_DIRNAME_IS_CANONICAL = 64L;

	public const long VCREATEDIR_MODERATION_STATUS_OFFSET = 128L;

	public const long VCREATEDIR_MODERATION_STATUS_MASK = 896L;

	public const long VPATCHLINKWEB_PATCHPREFIX = 1L;

	public const long VPATCHLINKWEB_MIGRATIONSEM = 2L;

	public const long VAUDITFLAG_DELETE = 8L;

	public const long VAUDITFLAG_CHILDDELETE = 64L;

	public const long V_LVWP_GUID = 48841L;

	public const long V_LVFP_GUID = 3417184L;

	public const long V_ULFF_NONE = 0L;

	public const long V_ULFF_SCHEMAMODIFIED = 1L;

	public const long V_ULFF_FIELDUPDATEONLYCHANGEDBUILDVERSION = 2L;

	public const long V_ULFF_SYSTEMUPDATE = 4L;
}
