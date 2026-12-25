"""Validate YAML configuration and repository-specific issue defaults."""
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

import yaml

# Dependabot's target-branch names the active release branch; CI checks that it exists.
RELEASE_BRANCH = re.compile(r'release/\d+\.\d+\.\d+')
# Every pip install of the hash-locked tools must verify hashes and refuse source builds.
PIP_FLAGS = ('--require-hashes', '--only-binary=:all:')
# codeql-action's init and analyze steps must share a version, so Dependabot moves them in one group (#279).
CODEQL_GROUP_PATTERN = 'github/codeql-action*'
# A run step that starts Python or Node.js needs the interpreter installed by an earlier
# setup step of the same job, at an exact X.Y.Z version, not the runner image's copy.
RUNTIMES = {'python': ('actions/setup-python@', 'python-version'),
            'node': ('actions/setup-node@', 'node-version')}
RUNTIME_COMMAND = re.compile(r'(?:^|[\s;&|(])(python3?|node)(?=\s|$)', re.M)
EXACT_VERSION = re.compile(r'\d+\.\d+\.\d+')
REQUIREMENT = re.compile(r'[A-Za-z0-9][A-Za-z0-9._-]*==[^\s;]+(?:\s+--hash=sha256:[0-9a-f]{64})+')
# Fields each issue form must require, so triage starts from verifiable reports.
REQUIRED_FORM_FIELDS = {
    'bug.yml': ('commit', 'model', 'reproduce', 'expected', 'observed', 'environment', 'acceptance',
                'validation', 'dependencies', 'target_end_date'),
    'documentation.yml': ('location', 'problem', 'correction', 'source', 'acceptance', 'validation',
                          'dependencies', 'target_end_date'),
    'feature.yml': ('area', 'problem', 'contract', 'acceptance', 'boundary', 'dependencies',
                    'target_end_date'),
}


class UniqueLoader(yaml.SafeLoader):
    """Reject duplicate YAML keys instead of silently overwriting values."""


def unique_mapping(loader: UniqueLoader, node: yaml.MappingNode) -> dict[Any, Any]:
    result: dict[Any, Any] = {}
    for key_node, value_node in node.value:
        key = loader.construct_object(key_node)
        if key in result:
            raise ValueError(f'duplicate YAML key: {key}')
        result[key] = loader.construct_object(value_node)
    return result


UniqueLoader.add_constructor(yaml.resolver.BaseResolver.DEFAULT_MAPPING_TAG, unique_mapping)


def unrequired_fields(form: str, body: list[dict[str, Any]]) -> list[str]:
    """The fields REQUIRED_FORM_FIELDS names for a form that it lacks or leaves optional."""
    required = {field.get('id') for field in body if (field.get('validations') or {}).get('required') is True}
    return [name for name in REQUIRED_FORM_FIELDS.get(form, ()) if name not in required]


# The workflows name the default branch in their branch filters; CI passes the real one.
DEFAULT_BRANCH = 'main'
FILTERED_EVENTS = ('push', 'pull_request', 'pull_request_target')


def branch_matches(pattern: str, branch: str) -> bool:
    """GitHub's filter pattern: ** crosses '/' and **/ may match no directory; * does
    not cross '/'; ? and + quantify the preceding character (zero or one, one or
    more); [...] is a character class."""
    regex = ''
    i = 0
    while i < len(pattern):
        if pattern.startswith('**/', i):
            # A globstar segment can match zero directories: **/main selects main.
            regex, i = regex + '(?:.*/)?', i + 3
        elif pattern.startswith('**', i):
            regex, i = regex + '.*', i + 2
        elif pattern[i] == '*':
            regex, i = regex + '[^/]*', i + 1
        elif pattern[i] in '?+' and regex and not regex.endswith(('*', '?', '+')):
            regex, i = regex + pattern[i], i + 1
        elif pattern[i] == '[' and ']' in pattern[i + 1:]:
            close = pattern.index(']', i + 1)
            body = pattern[i + 1:close].replace('\\', '\\\\')
            regex, i = regex + '[' + body + ']', close + 1
        else:
            regex, i = regex + re.escape(pattern[i]), i + 1
    return re.fullmatch(regex, branch) is not None


def filter_includes(patterns: list[str], branch: str) -> bool:
    """Whether a branches list selects the branch; a later '!pattern' excludes it again."""
    selected = False
    for pattern in patterns:
        if pattern.startswith('!'):
            if branch_matches(pattern[1:], branch):
                selected = False
        elif branch_matches(pattern, branch):
            selected = True
    return selected


def branch_filter_errors(data: dict[Any, Any], default_branch: str) -> list[str]:
    """Branch filters that would leave the default branch out of a push or pull-request event."""
    triggers = data.get('on', data.get(True)) or {}
    errors = []
    for event in FILTERED_EVENTS:
        config = triggers.get(event) if isinstance(triggers, dict) else None
        if not isinstance(config, dict):
            continue
        branches = config.get('branches')
        if branches is not None and not filter_includes([str(b) for b in branches], default_branch):
            errors.append(f'{event}.branches does not include the default branch {default_branch}')
        ignored = config.get('branches-ignore')
        if ignored is not None and filter_includes([str(b) for b in ignored], default_branch):
            errors.append(f'{event}.branches-ignore excludes the default branch {default_branch}')
    return errors


def inspect_config(root: Path, default_branch: str = DEFAULT_BRANCH) -> list[str]:
    errors: list[str] = []
    manifest = json.loads((root / '.github/labels.json').read_text(encoding='utf-8'))
    labels = {label['name'] for label in manifest['core']}
    for path in sorted((root / '.github').rglob('*.yml')):
        try:
            data = yaml.load(path.read_text(encoding='utf-8'), Loader=UniqueLoader)
            if not isinstance(data, dict):
                raise ValueError('expected a YAML mapping')
            if path.parent.name == 'workflows':
                check_workflow(data)
                problems = branch_filter_errors(data, default_branch)
                if problems:
                    raise ValueError('; '.join(problems))
            if path.parent.name == 'ISSUE_TEMPLATE' and path.name != 'config.yml':
                check_issue_form(path.name, data, labels)
            if path.name == 'dependabot.yml':
                check_dependabot(data, labels)
        except (yaml.YAMLError, ValueError, KeyError, TypeError) as exc:
            errors.append(f'{path.relative_to(root)}: {exc}')
    errors += inspect_requirements(root)
    return errors


def runtime_errors(steps: list[dict[str, Any]]) -> list[str]:
    """Runtimes that a run step starts before a setup step installed them at an exact version."""
    installed: set[str] = set()
    errors = []
    for step in steps:
        action = str(step.get('uses', ''))
        for runtime, (prefix, key) in RUNTIMES.items():
            if action.startswith(prefix):
                version = str((step.get('with') or {}).get(key, ''))
                if not EXACT_VERSION.fullmatch(version):
                    errors.append(f'{prefix.rstrip("@")} needs an exact {key}, not {version!r}')
                installed.add(runtime)
        for command in RUNTIME_COMMAND.findall(str(step.get('run', ''))):
            runtime = 'node' if command == 'node' else 'python'
            if runtime not in installed:
                errors.append(f'{command} runs before {RUNTIMES[runtime][0].rstrip("@")} installs it')
    return errors


def check_workflow(data: dict[Any, Any]) -> None:
    """Actions are SHA-pinned, checkouts persist no credentials, pip installs verify hashes and
    runtimes are installed at an exact version before use."""
    for job in data.get('jobs', {}).values():
        for step in [job, *job.get('steps', [])]:
            action = step.get('uses', '')
            if action and not action.startswith('./'):
                if not re.fullmatch(r'[\w./-]+@[0-9a-f]{40}', action):
                    raise ValueError(f'unpinned action: {action}')
            if action.startswith('actions/checkout@'):
                if step.get('with', {}).get('persist-credentials') is not False:
                    raise ValueError('checkout must disable persisted credentials')
            for command in pip_installs(str(step.get('run', ''))):
                if not all(flag in command.split() for flag in PIP_FLAGS):
                    raise ValueError(f'pip install without {" ".join(PIP_FLAGS)}: {command}')
        problems = runtime_errors(job.get('steps', []))
        if problems:
            raise ValueError(problems[0])


def check_issue_form(name: str, data: dict[Any, Any], labels: set[str]) -> None:
    """Catalogue labels with one priority, the owner as assignee, unique IDs and the required fields."""
    chosen = data.get('labels', [])
    if not chosen or set(chosen) - labels:
        raise ValueError('unknown or missing issue labels')
    if len(set(chosen) & {'P1', 'P2', 'P3'}) != 1:
        raise ValueError('one priority required')
    if 'danielep71' not in data.get('assignees', []):
        raise ValueError('owner assignee required')
    ids = [field['id'] for field in data['body'] if field['type'] != 'markdown']
    if len(ids) != len(set(ids)):
        raise ValueError('duplicate issue form field ID')
    missing = unrequired_fields(name, data['body'])
    if missing:
        raise ValueError(f'issue form must require: {", ".join(missing)}')


def check_dependabot(data: dict[Any, Any], labels: set[str]) -> None:
    """Version 2, catalogue labels, one release/X.Y.Z target, the pip entry and the codeql-action group."""
    if data.get('version') != 2:
        raise ValueError('Dependabot version 2 required')
    for update in data['updates']:
        if set(update.get('labels', [])) - labels:
            raise ValueError('unknown Dependabot label')
        if not RELEASE_BRANCH.fullmatch(str(update.get('target-branch', ''))):
            raise ValueError('Dependabot must target the active release branch, release/X.Y.Z')
    if len({update['target-branch'] for update in data['updates']}) != 1:
        raise ValueError('every Dependabot entry must target the same active release branch')
    if not any(update.get('package-ecosystem') == 'pip' and update.get('directory') == '/tools'
               for update in data['updates']):
        raise ValueError('Dependabot must update the pip requirements in /tools')
    for update in data['updates']:
        if update.get('package-ecosystem') != 'github-actions':
            continue
        patterns = [pattern for group in (update.get('groups') or {}).values()
                    for pattern in group.get('patterns', [])]
        if CODEQL_GROUP_PATTERN not in patterns:
            raise ValueError(f'Dependabot must group {CODEQL_GROUP_PATTERN}: init and analyze must share a version')


def logical_lines(text: str) -> list[str]:
    """Lines with backslash continuations joined and comments removed."""
    joined = re.sub(r'[ \t]*\\[ \t]*\n[ \t]*', ' ', text)
    return [line.split('#', 1)[0].strip() for line in joined.splitlines() if line.split('#', 1)[0].strip()]


def pip_installs(script: str) -> list[str]:
    return [line for line in logical_lines(script) if re.search(r'\bpip install\b', line)]


def inspect_requirements(root: Path) -> list[str]:
    """Every requirement in tools/requirements*.txt is pinned and carries at least one hash."""
    errors: list[str] = []
    for path in sorted((root / 'tools').glob('requirements*.txt')):
        for line in logical_lines(path.read_text(encoding='utf-8')):
            if not REQUIREMENT.fullmatch(line):
                errors.append(f'{path.relative_to(root)}: requirement without an exact pin and hash: '
                              f'{line.split()[0]}')
    return errors


def dependabot_targets(root: Path) -> list[str]:
    """The distinct target-branch values of .github/dependabot.yml, parsed as YAML."""
    data = yaml.load((root / '.github/dependabot.yml').read_text(encoding='utf-8'), Loader=UniqueLoader)
    return sorted({str(update['target-branch']) for update in data['updates'] if 'target-branch' in update})


if __name__ == '__main__':
    if sys.argv[1:] == ['--dependabot-targets']:
        print('\n'.join(dependabot_targets(Path(__file__).resolve().parents[1])))
        raise SystemExit(0)
    problems = inspect_config(Path(__file__).resolve().parents[1],
                              os.environ.get('DEFAULT_BRANCH') or DEFAULT_BRANCH)
    if problems:
        raise SystemExit('\n'.join(problems))
    print('YAML and repository configuration checks passed.')
