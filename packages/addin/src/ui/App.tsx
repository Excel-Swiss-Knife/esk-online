import { useEffect, useState } from "react";
import { Button, Link, MessageBar, MessageBarBody, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n";
import { BUILD, menusOutdated } from "../build";
import { getView, setView, subscribeView, type ViewId } from "../store";
import { Home } from "./Home";
import { InstallPage } from "./InstallPage";
import { TOOLS } from "./registry";

const useStyles = makeStyles({
  root: { padding: tokens.spacingHorizontalM, display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  back: { alignSelf: "flex-start", marginLeft: "-8px" },
});

export function App({ inExcel }: { inExcel: boolean }) {
  const s = useStyles();
  const [view, setLocalView] = useState<ViewId>(getView());
  useEffect(() => subscribeView(setLocalView), []);

  if (!inExcel) return <InstallPage />;

  const tool = TOOLS.find((x) => x.id === view);
  if (!tool) {
    return (
      <div className={s.root}>
        <Text size={500} weight="semibold">
          {t("app.title")}
        </Text>
        {menusOutdated(location.search) && (
          <MessageBar intent="info" layout="multiline">
            <MessageBarBody>
              {t("app.menusOutdated")}{" "}
              <Link href={BUILD.site} target="_blank">
                {t("app.menusUpdate")}
              </Link>
            </MessageBarBody>
          </MessageBar>
        )}
        <Home />
        <Text size={200}>{t("app.version", { version: BUILD.version + (BUILD.channel === "prod" ? "" : ` ${BUILD.channel.toUpperCase()}`) })}</Text>
      </div>
    );
  }
  const supported = !tool.minApi || Office.context.requirements.isSetSupported("ExcelApi", tool.minApi);
  return (
    <div className={s.root}>
      <Button className={s.back} appearance="subtle" size="small" onClick={() => setView("home")}>
        ← {t("app.tools")}
      </Button>
      <Text size={400} weight="semibold">
        {t(`tool.${tool.id}`)}
      </Text>
      {/* key: ogni strumento riparte pulito quando se ne sceglie un altro */}
      <div key={tool.id}>{supported ? tool.render() : <Text>{t("app.unsupported")}</Text>}</div>
    </div>
  );
}
