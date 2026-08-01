#pragma once

// -----------------------------------------------------------------------------
// pckvmctl <-> pckvm IPC protocol — the single source of truth shared by both
// the server (inside pckvm.exe) and the client (pckvmctl.exe).
//
// Transport: a Windows named pipe in message mode, one JSON object per message.
// Naming:    \\.\pipe\pckvm.s<sessionId>.<instance>
//            The Windows session id scopes pipes to the interactive session, so
//            two logged-in users never collide and enumeration only ever finds
//            our own instances.
//
// This header deliberately has NO dependency on <Windows.h> or nlohmann/json:
// it holds only names, codes, and pure string helpers, so it stays trivially
// testable and cheap to include on both sides.
// -----------------------------------------------------------------------------

#include <string>

namespace pckvm::ipc {

// Bumped whenever the wire shape changes incompatibly. Every request and every
// response carries this; a mismatch is rejected before any side effect runs.
inline constexpr int kProtocolVersion = 1;

// Largest message we will read or write. Guards against a runaway/hostile peer.
inline constexpr unsigned kMaxMessageBytes = 64u * 1024u;

// The pipe path is "\\.\pipe\" + kPipePrefix + "s<sessionId>." + instance.
inline constexpr const char* kPipeRoot   = "\\\\.\\pipe\\";
inline constexpr const char* kPipePrefix = "pckvm.";

// ---- Command names (the "cmd" field of a request) ---------------------------
// Implemented in step 1:
inline constexpr const char* kCmdList     = "list";       // enumerate running instances
inline constexpr const char* kCmdGetState = "get-state";  // liveness + config snapshot
inline constexpr const char* kCmdGetImage = "get-image";  // screenshot to a file, path returned
inline constexpr const char* kCmdHelp     = "help";       // human/agent self-description
inline constexpr const char* kCmdPing     = "ping";       // server reachable? (no side effects)

// Reserved for later steps (declared now so the help manifest is complete and
// the names never drift):
inline constexpr const char* kCmdInjectKeyboard = "inject-keyboard";
inline constexpr const char* kCmdInjectMouse    = "inject-mouse";
inline constexpr const char* kCmdGetText        = "get-text";
inline constexpr const char* kCmdSetConfig      = "set-config";
inline constexpr const char* kCmdSession        = "session";
inline constexpr const char* kCmdRequestHuman   = "request-human";

// ---- Error codes (the "error.code" field) -----------------------------------
// SCREAMING_SNAKE strings, not numbers, so they are self-explaining to an agent.
inline constexpr const char* kErrProtocolMismatch      = "PROTOCOL_MISMATCH";
inline constexpr const char* kErrUnknownCommand        = "UNKNOWN_COMMAND";
inline constexpr const char* kErrBadRequest            = "BAD_REQUEST";
inline constexpr const char* kErrNotImplemented        = "NOT_IMPLEMENTED";
inline constexpr const char* kErrNotConnected          = "NOT_CONNECTED";           // serial bridge down
inline constexpr const char* kErrNoFrame               = "NO_FRAME";                // no video frame yet
inline constexpr const char* kErrRemoteControlDisabled = "REMOTE_CONTROL_DISABLED"; // injection gate off
inline constexpr const char* kErrInstanceRequired      = "INSTANCE_REQUIRED";       // >1 instance, none chosen
inline constexpr const char* kErrInstanceNotFound      = "INSTANCE_NOT_FOUND";
inline constexpr const char* kErrInternal              = "INTERNAL";
inline constexpr const char* kErrOutcomeUnknown        = "OUTCOME_UNKNOWN";         // conn lost mid-action
inline constexpr const char* kErrPreconditionUnmet     = "PRECONDITION_UNMET";      // --expect-text not on screen; inject refused

// ---- Pure helpers -----------------------------------------------------------

// The instance-specific pipe segment, e.g. "pckvm.s1.DRV". Sessions and clients
// in the same interactive session derive the identical string.
inline std::string PipeLeafName(unsigned long sessionId, const std::string& instance) {
    return std::string(kPipePrefix) + "s" + std::to_string(sessionId) + "." + instance;
}

// The full path to open/create, e.g. "\\.\pipe\pckvm.s1.DRV".
inline std::string PipePath(unsigned long sessionId, const std::string& instance) {
    return std::string(kPipeRoot) + PipeLeafName(sessionId, instance);
}

// Given a bare pipe leaf name found while enumerating "\\.\pipe\", return true
// and fill `instance` if it belongs to our session; false otherwise. Keeps the
// parsing rule next to the formatting rule so they can't drift apart.
inline bool ParsePipeLeafName(const std::string& leaf, unsigned long ourSessionId,
                              std::string& instanceOut) {
    const std::string prefix = std::string(kPipePrefix) + "s";
    if (leaf.rfind(prefix, 0) != 0) {
        return false;  // not one of ours
    }
    const std::size_t sidStart = prefix.size();
    const std::size_t dot = leaf.find('.', sidStart);
    if (dot == std::string::npos || dot == sidStart) {
        return false;
    }
    unsigned long sid = 0;
    for (std::size_t i = sidStart; i < dot; ++i) {
        const char c = leaf[i];
        if (c < '0' || c > '9') {
            return false;
        }
        sid = sid * 10 + static_cast<unsigned long>(c - '0');
    }
    if (sid != ourSessionId) {
        return false;  // another interactive session's instance
    }
    instanceOut = leaf.substr(dot + 1);
    return !instanceOut.empty();
}

}  // namespace pckvm::ipc
