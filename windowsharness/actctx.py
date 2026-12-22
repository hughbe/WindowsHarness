"""KERNEL32's activation contexts (Windows XP and later), which say which side-by-side versions of DLLs, window classes and
COM classes a thread's calls get. A context is only a handle here: activating one changes no lookup. The one kind of
search that finds something is for a DLL in a side-by-side folder (WinSxS), such as Visual C++ 2005's and 2008's run-time
libraries. Windows loads a DLL from there only for a program or DLL whose manifest names its assembly, with that
manifest's context active, so the library's own search for its name as it starts succeeds."""

from .filesystem import _text
from .winapi import api

ACTIVATION_CONTEXT_BASIC_INFORMATION = 1
QUERY_ACTCTX_FLAG_USE_ACTIVE_ACTCTX = 0x4
ACTIVATION_CONTEXT_SECTION_DLL_REDIRECTION = 2
ERROR_INVALID_PARAMETER, ERROR_INSUFFICIENT_BUFFER, ERROR_SXS_KEY_NOT_FOUND = 87, 122, 14007
FIRST = 0x00D00000


def _contexts(emu) -> dict:
    """The contexts made so far, how often each is held, and the threads' stacks of active ones."""
    return emu.state.setdefault("activation_contexts", {"held": {}, "active": {}})


def _active(emu) -> list:
    from . import threads

    return _contexts(emu)["active"].setdefault(threads.current_id(emu), [])


def _create(emu, p_actctx):
    held = _contexts(emu)["held"]
    handle = FIRST + 16 * (len(held) + 1)
    held[handle] = 1
    return handle


for _name in ("CreateActCtxA", "CreateActCtxW"):
    api(_name, 1)(_create)


@api("AddRefActCtx", 1)
def AddRefActCtx(emu, handle):
    held = _contexts(emu)["held"]
    if handle in held:
        held[handle] += 1


@api("ReleaseActCtx", 1)
def ReleaseActCtx(emu, handle):
    held = _contexts(emu)["held"]
    if handle in held:
        held[handle] -= 1


@api("ActivateActCtx", 2)
def ActivateActCtx(emu, handle, p_cookie):
    """Puts the context on the thread's stack; NULL is the process's default one. The cookie is the stack's depth."""
    stack = _active(emu)
    stack.append(handle)
    emu.put_ptr(p_cookie, len(stack))
    return 1


@api("DeactivateActCtx", 2)
def DeactivateActCtx(emu, flags, cookie):
    stack = _active(emu)
    if not 0 < cookie <= len(stack):
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    del stack[cookie - 1:]
    return 1


@api("GetCurrentActCtx", 1)
def GetCurrentActCtx(emu, p_handle):
    stack = _active(emu)
    handle = stack[-1] if stack else 0
    AddRefActCtx(emu, handle)
    emu.put_ptr(p_handle, handle)
    return 1


@api("QueryActCtxW", 7)
def QueryActCtxW(emu, flags, handle, instance, kind, buffer, size, p_needed):
    """ActivationContextBasicInformation: the context and its flags. A module here has no context of its own, so asked for
    a module's (or an address's) it gives the default context, NULL."""
    if kind != ACTIVATION_CONTEXT_BASIC_INFORMATION:
        raise NotImplementedError(f"QueryActCtxW: information class {kind}")
    needed = emu.arch.layout("PI").size
    if p_needed:
        emu.put_ptr(p_needed, needed)
    if size < needed or not buffer:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    stack = _active(emu)
    if flags & QUERY_ACTCTX_FLAG_USE_ACTIVE_ACTCTX:
        handle = stack[-1] if stack else 0
    elif handle not in _contexts(emu)["held"]:
        handle = 0
    emu.put("PI", buffer, handle, 0)
    return 1


def _find_string(emu, section, name: str) -> int:
    """Whether the section names the DLL. What it says of it (ACTCTX_SECTION_KEYED_DATA) isn't filled in: the run-time
    libraries only ask whether they're there."""
    ending = "\\" + name.upper()
    if section == ACTIVATION_CONTEXT_SECTION_DLL_REDIRECTION and any(
            "\\WINSXS\\" in path.upper() and path.upper().endswith(ending) for path in emu.files):
        return 1
    emu.last_error = ERROR_SXS_KEY_NOT_FOUND
    return 0


@api("FindActCtxSectionStringA", 5)
def FindActCtxSectionStringA(emu, flags, extension, section, p_name, p_data):
    return _find_string(emu, section, _text(emu, p_name, False))


@api("FindActCtxSectionStringW", 5)
def FindActCtxSectionStringW(emu, flags, extension, section, p_name, p_data):
    return _find_string(emu, section, _text(emu, p_name, True))


@api("FindActCtxSectionGuid", 5)
def FindActCtxSectionGuid(emu, flags, extension, section, p_guid, p_data):
    emu.last_error = ERROR_SXS_KEY_NOT_FOUND
    return 0
