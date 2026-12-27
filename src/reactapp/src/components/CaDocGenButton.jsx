import { makeStyles, tokens, Button } from "@fluentui/react-components";
import * as React from "react";
import { CalendarMonthRegular, } from "@fluentui/react-icons";
import { useMsal } from "@azure/msal-react";
import { useState } from 'react';
import { MessageBar, MessageBarActions, MessageBarBody, Spinner } from "@fluentui/react-components";
import { getAccessToken } from "../auth"

const useStyles = makeStyles({
    wrapper: {
        marginTop: tokens.spacingVerticalM,
        columnGap: "15px",
        display: "flex",
    },
});

const download = (bytes) => {
    const type = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
    const url = URL.createObjectURL(new Blob([bytes], { type }));
    const link = document.createElement("a");
    link.href = url;
    link.download = "Conditional Access Policy Documentation.pptx";
    document.body.appendChild(link);
    link.click();
    link.remove();
    // The browser needs the address a little longer, to start the download.
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
};

export const CaDocGenButton = ({ isManual, caPolicyJson, maskOptions, groupSlidesByState}) => {
    const styles = useStyles();
    const { instance } = useMsal();
    const [showProgress, setShowProgress] = useState(false);
    const [errorMessage, setErrorMessage] = useState(null);

    const dismissAlert = () => {
        setErrorMessage(null);
    }

    const handleClick = async () => {
        setShowProgress(true);
        setErrorMessage(null);

        const masked = maskOptions ?? [];
        const options = {
            isMaskPolicy: masked.includes("Policy name"),
            isMaskGroup: masked.includes("Group"),
            isMaskUser: masked.includes("User"),
            isMaskApplication: masked.includes("Application"),
            isMaskTenant: masked.includes("External tenant"),
            isMaskTermsOfUse: masked.includes("Terms of use"),
            isMaskNamedLocation: masked.includes("Named location"),
            groupSlidesByState: groupSlidesByState ?? true,
        };

        try {
            // The deck is made here in the browser. Its code and template are only loaded when they are needed.
            const { DeckError, deckFromJson, deckFromTenant } = await import("../deck");
            try {
                if (isManual) {
                    download(await deckFromJson(caPolicyJson, options));
                } else {
                    const token = await getAccessToken(instance);
                    // Undefined means the browser is on its way to the sign-in page.
                    if (token === undefined) { return; }
                    download(await deckFromTenant(token, options));
                }
            } catch (error) {
                if (!(error instanceof DeckError)) { throw error; }
                setErrorMessage(error.message);
            }
        } catch (error) {
            console.error(error);
            setErrorMessage("Sorry something went wrong. Please try again.");
        }
        setShowProgress(false);
    };

    return (
        <>
            <div className={styles.wrapper}>
                <Button appearance="primary" icon={<CalendarMonthRegular />}
                    onClick={handleClick}
                    disabled={showProgress}
                >
                    Generate documentation
                </Button> {showProgress && <Spinner label="Creating presentation..." size="small" />}
            </div>
            {errorMessage &&
                <div style={{ display: "flex", flexDirection: "column", gap: "10px", marginTop: "20px" }}>
                    <MessageBar intent="error" layout="multiline">
                        <MessageBarBody>{errorMessage}</MessageBarBody>
                        <MessageBarActions>
                            <Button appearance="transparent" onClick={dismissAlert}>Dismiss</Button>
                        </MessageBarActions>
                    </MessageBar>
                </div>
            }
        </>
    );
};