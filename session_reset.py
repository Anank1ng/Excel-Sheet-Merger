UPLOAD_KEY = 'excel_source_upload'


def reset_processing_state(state):
    for key in list(state.keys()):
        if key != UPLOAD_KEY and not key.startswith(('merge_', 'rename_')):
            del state[key]


def sync_source(state, identity):
    if identity is None:
        reset_processing_state(state)
        return
    if state.get('split_file') != identity:
        reset_processing_state(state)
        state['split_file'] = identity

