import stubs, importlib.util, sys, os
def load(path):
    spec = importlib.util.spec_from_file_location("ig_mod", path)
    m = importlib.util.module_from_spec(spec)
    sys.modules["ig_mod"]=m
    spec.loader.exec_module(m)
    m.DEBUG_LOG=False
    return m
