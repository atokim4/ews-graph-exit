// Names and members mirror the EWS Managed API 2.2 so existing call sites compile unchanged.
namespace Microsoft.Exchange.WebServices.Data;

public enum ExchangeVersion { Exchange2007_SP1, Exchange2010, Exchange2010_SP1, Exchange2010_SP2, Exchange2013, Exchange2013_SP1 }

public enum WellKnownFolderName
{
    Calendar, Contacts, DeletedItems, Drafts, Inbox, Journal, Notes, Outbox, SentItems, Tasks, MsgFolderRoot,
    PublicFoldersRoot, Root, JunkEmail, SearchFolders, VoiceMail, RecoverableItemsRoot, RecoverableItemsDeletions,
    RecoverableItemsVersions, RecoverableItemsPurges, ArchiveRoot, ArchiveMsgFolderRoot, ArchiveDeletedItems,
    ArchiveRecoverableItemsRoot, ArchiveRecoverableItemsDeletions, ArchiveRecoverableItemsVersions,
    ArchiveRecoverableItemsPurges, SyncIssues, Conflicts, LocalFailures, ServerFailures, RecipientCache,
    QuickContacts, ConversationHistory, ToDoSearch,
}

public enum BodyType { HTML, Text, Best }
public enum Importance { Low, Normal, High }
public enum BasePropertySet { IdOnly, FirstClassProperties }
public enum SortDirection { Ascending, Descending }
public enum OffsetBasePoint { Beginning, End }
public enum FolderTraversal { Shallow, Deep, SoftDeleted }
public enum ItemTraversal { Shallow, SoftDeleted, Associated }
public enum LogicalOperator { And, Or }
public enum ContainmentMode { FullString, Prefixed, Substring, PrefixOnWords, ExactPhrase }
public enum ComparisonMode { Exact, IgnoreCase, IgnoreNonSpacingCharacters, IgnoreCaseAndNonSpacingCharacters }
public enum DeleteMode { HardDelete, SoftDelete, MoveToDeletedItems }
public enum ConflictResolutionMode { NeverOverwrite, AutoResolve, AlwaysOverwrite }
public enum MessageDisposition { SaveOnly, SendOnly, SendAndSaveCopy }
public enum SendInvitationsMode { SendToNone, SendOnlyToAll, SendToAllAndSaveCopy }
public enum ChangeType { Create, Update, Delete, ReadFlagChange }
public enum SyncFolderItemsScope { NormalItems, NormalAndAssociatedItems }
public enum ConnectingIdType { PrincipalName, SID, SmtpAddress }

/// <summary>Subset of EWS response codes the shim can produce (Graph error codes are mapped onto these).</summary>
public enum ServiceError
{
    NoError, ErrorAccessDenied, ErrorAttachmentNotFound, ErrorFolderNotFound, ErrorInternalServerError,
    ErrorInvalidIdMalformed, ErrorInvalidRecipients, ErrorInvalidRequest, ErrorInvalidSyncStateData,
    ErrorItemNotFound, ErrorMailboxNotEnabledForRESTAPI, ErrorNonExistentMailbox, ErrorQuotaExceeded,
    ErrorServerBusy, ErrorTimeoutExpired, ErrorUnsupportedQueryFilter, ErrorInvalidPropertyRequest,
}
