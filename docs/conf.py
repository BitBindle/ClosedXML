# Configuration file for the Sphinx documentation builder.
#
# This file only contains a selection of the most common options. For a full
# list see the documentation:
# http://www.sphinx-doc.org/en/master/config

# -- Path setup --------------------------------------------------------------

# If extensions (or modules to document with autodoc) are in another directory,
# add these directories to sys.path here. If the directory is relative to the
# documentation root, use os.path.abspath to make it absolute, like shown here.
#
import os
import re
import subprocess
import sys
sys.path.insert(0, os.path.abspath('../ClosedXML'))

# -- Project information -----------------------------------------------------

project = 'ClosedXML'

# Directory.Build.props defines the major and the minor version of the library.
docs_dir = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(docs_dir, '..', 'Directory.Build.props'), encoding='utf-8') as props:
    release = re.search('<VersionMajorMinor>(.+?)</VersionMajorMinor>', props.read()).group(1)

# -- General configuration ---------------------------------------------------

# Add any Sphinx extension module names here, as strings. They can be
# extensions coming with Sphinx (named 'sphinx.ext.*') or your custom
# ones.
extensions = [
    'sphinx.ext.autodoc',
    'sphinx.ext.todo',
    'sphinx_rtd_theme',
    'sphinx_csharp',
    'breathe',
    'linuxdoc.rstFlatTable', # Table with row/col spans
]

# Add any paths that contain templates here, relative to this directory.
templates_path = ['_templates']

# List of patterns, relative to source directory, that match files and
# directories to ignore when looking for source files.
# This pattern also affects html_static_path and html_extra_path.
exclude_patterns = ['_build', 'Thumbs.db', '.DS_Store']

# -- Options for doxygen output ----------------------------------------------
# The API pages read the XML files that Doxygen makes from the source code.
subprocess.run(['doxygen', '-q'], cwd=docs_dir, check=True)

# -- Options for HTML output -------------------------------------------------

# The theme to use for HTML and HTML Help pages.  See the documentation for
# a list of builtin themes.
#
html_theme = 'sphinx_rtd_theme'
pygments_style = 'sphinx'

# Add any paths that contain custom static files (such as style sheets) here,
# relative to this directory. They are copied after the builtin static files,
# so a file named "default.css" will overwrite the builtin "default.css".
html_static_path = []
html_css_files = []
html_theme_options = {
    'navigation_depth': 2,
}

# Breathe Configuration
breathe_projects = { "ClosedXML" : "./xml" }
breathe_default_project = "ClosedXML"
