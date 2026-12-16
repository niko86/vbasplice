//! The findings of a VBA project's modules: the container side of `lint`.
//!
//! The language layer ([`language`]) takes a source as text and knows nothing
//! of where it came from (ADR-0004). This is what stands between: it reads
//! the modules in order of name, decodes each source from the project's code
//! page, hands the text over, and puts the module's name to what comes back.
//! It is also where the host is settled, from what the package's main
//! document says and what the caller says, and told to the layer as a value.

use crate::code_page::AssumedCodePage;
use crate::error::{Error, Result};
use crate::language::{self, Finding, Host, Rule};
use crate::open::VbaProject;

/// What the rules found in a VBA project.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Findings {
    /// The findings, by module in order of name, and within a module as the
    /// language layer gives them.
    pub findings: Vec<ModuleFinding>,
    /// The rules wanted that were not run for want of their host, in the
    /// order of [`Rule::ALL`].
    pub not_run: Vec<Rule>,
    /// The host the rules were run for: the one the package's main document
    /// says, or else the one the caller said, or none.
    pub host: Option<Host>,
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
    /// The host the rules are run for: the one the package's main document
    /// says, or else `told`, the one the caller says. Where the two differ
    /// the caller is refused, as for a mistake on the command line: the
    /// rules about the host it says would report falsely on another's object
    /// model (ADR-0004), and leaving them out unsaid would pass for running
    /// them.
    pub(crate) fn settled_host(&self, told: Option<Host>) -> Result<Option<Host>> {
        match (self.host(), told) {
            (Some(said), Some(told)) if said != told => Err(Error::usage(format!(
                "the package's main document says its host is {}, so --host {} is not \
                 taken: the rules about {} would report falsely on it; leave --host \
                 out, which is for a VBA project given on its own",
                said.name(),
                told.as_str(),
                told.name()
            ))),
            (said, told) => Ok(said.or(told)),
        }
    }

    /// The findings of the rules in `rules` in the module named `module`,
    /// matched as `get` matches it, or in every module, in order of name,
    /// where none is named.
    ///
    /// The host is the one the package's main document says. `host` is the
    /// one the caller says, which stands where the main document says none
    /// vbasplice knows, and for a VBA project given on its own; the two are
    /// settled by [`settled_host`](Self::settled_host).
    pub fn findings(
        &mut self,
        module: Option<&str>,
        host: Option<Host>,
        rules: &[Rule],
    ) -> Result<Findings> {
        let host = self.settled_host(host)?;
        // Which rules are not run is the host's to say and no source's, so
        // an empty source says it, for a project with no module too.
        let not_run = language::findings("", host, rules).not_run;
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
            let found = language::findings(&source.text, host, rules);
            findings.extend(found.findings.into_iter().map(|finding| ModuleFinding {
                module: name.to_owned(),
                finding,
            }));
        }
        Ok(Findings {
            findings,
            not_run,
            host,
            assumed_code_page: modules.assumed_code_page(),
        })
    }
}
