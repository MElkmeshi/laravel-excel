use laravel::db::AnyTransaction;

pub async fn migrate(tx: &mut AnyTransaction<'_>) -> laravel::Result<()> {
    tx.schema()
        .create("groups", |table| {
            table.id();
            table.string("name");
            table.timestamps();
        })
        .await
}
