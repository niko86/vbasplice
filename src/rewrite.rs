//! A module's source with the findings of the rules wanted rewritten: the
//! container side of `rewrite`.
//!
//! The language layer ([`language`]) rewrites one source, told two facts
//! about its project as plain values (ADR-0004). This is what gathers them:
//! it reads every module of the project, decodes each source from the
//! project's code page, and hands the texts over, each with its module's
//! kind, so that a procedure declared or an event handled in any module
//! counts. It settles the host as `lint` does.

use crate::code_page::AssumedCodePage;
use crate::error::{Error, Result};
use crate::language::{self, Host, ProjectFacts, Rewritten, Rule};
use crate::open::VbaProject;

/// One module's source, rewritten.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleRewrite {
    /// The module's Unicode name, or its name where it has none.
    pub module: String,
    /// The source as `get` prints it, rewritten, and what became of each
    /// finding, with the rules not run.
    pub rewritten: Rewritten,
    /// The host the rules were run for, settled as `lint` settles it.
    pub host: Option<Host>,
    /// The code page the project is read in, where it records none and
    /// vbasplice had to choose one.
    pub assumed_code_page: Option<AssumedCodePage>,
}

impl VbaProject {
    /// The source of the module named `module`, matched as `get` matches
    /// it, with the findings of the rules in `rules` rewritten or refused.
    ///
    /// The host is settled as for [`findings`](Self::findings). Every module
    /// is read, and a source anywhere that does not decode refuses the whole
    /// answer: the project's facts gathered from part of it could let a
    /// rewrite through that the rest would refuse.
    pub fn rewrite(
        &mut self,
        module: &str,
        host: Option<Host>,
        rules: &[Rule],
    ) -> Result<ModuleRewrite> {
        let host = self.settled_host(host)?;
        let modules = self.modules()?;
        let wanted = modules.find(module)?;
        let mut sources = Vec::new();
        let mut kinds = Vec::new();
        let mut source = None;
        for each in modules.iter() {
            let decoded = modules.decode(&self.source(each)?);
            if decoded.replaced {
                return Err(Error::refused(format!(
                    "the module {}'s source holds bytes that do not decode from the VBA \
                     project's code page, so nothing is rewritten: the procedures and event \
                     handlers a rewrite must know of are read from every module; the get \
                     verb with --raw shows its bytes as they are stored",
                    each.display_name()
                )));
            }
            if std::ptr::eq(each, wanted) {
                source = Some(sources.len());
            }
            sources.push(decoded.text);
            kinds.push(each.module_type().kind());
        }
        // Where a procedure is a handler Excel runs depends on its module's
        // kind, so each source goes with its kind.
        let facts = ProjectFacts::of(
            sources
                .iter()
                .map(String::as_str)
                .zip(kinds.iter().copied()),
        );
        let source = source.expect("the module found is one of the project's");
        // A document module may be a worksheet's, where a bare reference
        // names that worksheet: the layer is told so, and refuses there.
        Ok(ModuleRewrite {
            module: wanted.display_name().to_owned(),
            rewritten: language::rewrite(&sources[source], kinds[source], host, rules, &facts),
            host,
            assumed_code_page: modules.assumed_code_page(),
        })
    }
}
