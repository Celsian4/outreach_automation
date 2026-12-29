"""Root conftest, for running all three test suites together from here.

With --import-mode=importlib, pytest names a test file after its path from this folder, so
webapp/tests/test_app.py becomes the module ``webapp.tests.test_app``. When ``webapp`` isn't
imported yet, pytest makes an empty stand-in for it, which hides the real package. Importing the
real packages first keeps them; pytest then only adds the ``tests`` part under each.
"""
import crecsearch  # noqa: F401
import templatemerge  # noqa: F401
import webapp  # noqa: F401
