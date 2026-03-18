from app import app
with open('routes.txt', 'w') as f:
    f.write("Listing ALL routes:\n")
    for rule in app.url_map.iter_rules():
        f.write(f"{rule.endpoint:20} {rule.methods} {rule.rule}\n")
