#![cfg(feature = "scout")]

mod common;

use laravel::model::model;
use laravel::search::Searchable;
use laravel::testing::prelude::*;
use laravel::time::Timestamp;
use laravel_excel::concerns::*;
use laravel_excel::{Excel, Type};

#[model(searchable, table = "users")]
pub struct Member {
    pub id: i64,
    #[search]
    pub name: String,
    pub email: String,
    pub password: String,
    pub created_at: Option<Timestamp>,
    pub updated_at: Option<Timestamp>,
}

impl Searchable for Member {}

struct MembersExport;

impl FromScout for MembersExport {
    type Model = Member;

    fn scout(&self) -> laravel::search::Query<Member> {
        Member::search("")
    }
}

impl WithMapping<Member> for MembersExport {
    fn map(&self, member: Member) -> impl IntoRows {
        [member.name, member.email]
    }
}

impl WithCustomChunkSize for MembersExport {
    fn chunk_size(&self) -> u64 {
        2
    }
}

laravel_excel::export!(MembersExport: FromScout, WithMapping, WithCustomChunkSize);

#[laravel::test(app = common::create)]
async fn a_search_is_exported_page_by_page(_app: Application) -> laravel::Result<()> {
    for (name, email) in [("A", "a@example.com"), ("B", "b@example.com"), ("C", "c@example.com")] {
        common::create_user(name, email).await?;
    }
    let csv = String::from_utf8(Excel::raw(&MembersExport, Type::Csv).await?)?;
    assert_eq!(csv.lines().count(), 3, "{csv}");
    for name in ["\"A\"", "\"B\"", "\"C\""] {
        assert!(csv.contains(name), "{csv}");
    }
    Ok(())
}
