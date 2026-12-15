//! The findings of a VBA project's modules: the container side of `lint`.
//!
//! The language layer ([`language`]) takes a source as text and knows nothing
//! of where it came from (ADR-0004). This is what stands between: it reads
//! the modules in order of name, decodes each source from the project's code
//! page, hands the text over, and puts the module's name to what comes back.

use crate::code_page::AssumedCodePage;
use crate::error::{Error, Result};
use crate::language::{self, Finding, Rule};
use crate::open::VbaProject;

/// What the rules found in a VBA project.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Findings {
    /// The findings, by module in order of name, and within a module as the
    /// language layer gives them.
    pub findings: Vec<ModuleFinding>,
    /// The code page the project is read in, where it records none and
    /// vbasplice had to choose one. Its sources are decoded in it.
    pub assumed_code_page: Option<AssumedCodePage>,
}

/// One finding, and the module it is in.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleFinding {
    /// The module's Unicode name, or its name where it has none.
    pub module: String,
    /// The rule, and the lines in the module's source as it is stored.
    pub finding: Finding,
}

impl VbaProject {
    /// The findings of the module named `module`, matched as `get` matches
    /// it, or of every module, in order of name, where none is named.
    ///
    /// A module whose source does not decode from the project's code page is
    /// refused, and with it the whole answer, as `fingerprint` refuses it:
    /// a rule cannot say what U+FFFD stood for, and findings for the modules
    /// that did decode would pass for the findings of them all. Only the
    /// sources asked for are read, so with one module named, another's
    /// stops nothing.
    pub fn findings(&mut self, module: Option<&str>) -> Result<Findings> {
        self.findings_of(module, &Rule::ALL)
    }

    /// The same, of the rules in `rules` and of no other. A source that does
    /// not decode is refused whichever rules are wanted.
    pub fn findings_of(&mut self, module: Option<&str>, rules: &[Rule]) -> Result<Findings> {
        let modules = self.modules()?;
        let mut wanted = match module {
            Some(name) => vec![modules.find(name)?],
            None => modules.iter().collect(),
        };
        // By the bytes of their names, as `fingerprint` orders them.
        wanted.sort_by_key(|module| module.display_name().as_bytes());
        let mut findings = Vec::new();
        for module in wanted {
            let name = module.display_name();
            let source = modules.decode(&self.source(module)?);
            if source.replaced {
                return Err(Error::refused(format!(
                    "the module {name}'s source holds bytes that do not decode from the \
                     VBA project's code page, so the package is not linted: findings for \
                     some of its modules could pass for findings for all of them; the get \
                     verb with --raw shows its bytes as they are stored"
                )));
            }
            findings.extend(language::findings_of(&source.text, rules).into_iter().map(
                |finding| ModuleFinding {
                    module: name.to_owned(),
                    finding,
                },
            ));
        }
        Ok(Findings {
            findings,
            assumed_code_page: modules.assumed_code_page(),
        })
    }
}
