# File Access Capability

## ADDED Requirements

### Requirement: Allowed directories

The system SHALL read or write a path taken from a tool argument only when its real location, after
resolving `..` and symlinks, lies inside an allowed directory. Allowed directories SHALL come from
`HWPX_MCP_ALLOWED_DIRS`, and default to the home directory, the OS temp directory and the server's working
directory when it is unset.

#### Scenario: Write outside the allowed directories

- **GIVEN** `HWPX_MCP_ALLOWED_DIRS` names a workspace
- **WHEN** `save_document` is called with an `output_path` outside it, or one that escapes it with `..` or through a symlinked directory
- **THEN** the call SHALL return an error naming the allowed directories
- **AND** no file SHALL be created at that path

#### Scenario: Name beginning with two dots

- **WHEN** a path inside an allowed directory has a component such as `..report.hwpx`
- **THEN** it SHALL be treated as inside

### Requirement: Tool-specific file kinds

Each tool SHALL accept only its own file extensions: save and create `.hwpx`; open `.hwpx` or `.hwp`;
text export `.txt` or `.md`; HTML export `.html` or `.htm`; PDF export `.pdf`; image insertion image
extensions. For reads the extension of a symlink's target SHALL also match.

#### Scenario: Wrong kind inside an allowed directory

- **WHEN** `export_to_text` is called with `output_path` `~/.bashrc`
- **THEN** the call SHALL return an error naming the accepted extensions

### Requirement: No writes through links

A write SHALL be refused when the destination already exists and is not a regular file.

#### Scenario: Symlink planted at the destination

- **GIVEN** `report.txt` is a symlink to another file
- **WHEN** `export_to_text` writes to `report.txt`
- **THEN** the call SHALL return an error
- **AND** the link target SHALL be unchanged
