import React from 'react';
import { useMsal } from '@azure/msal-react';
import { Button, Menu, MenuItem, MenuList, MenuPopover, MenuTrigger, Persona } from '@fluentui/react-components';
import { PersonRegular } from '@fluentui/react-icons';
import { canSignIn, signIn, signOut } from '../auth';

export const Login = () => {
    const { instance, accounts } = useMsal();
    const account = instance.getActiveAccount() ?? accounts[0];

    if (!canSignIn) { return null; }

    if (!account) {
        return (
            <Button appearance="subtle" icon={<PersonRegular />} onClick={() => signIn(instance)}>
                Sign In
            </Button>
        );
    }

    return (
        <Menu>
            <MenuTrigger disableButtonEnhancement>
                <Button appearance="subtle">
                    <Persona name={account.name ?? account.username} secondaryText={account.username} />
                </Button>
            </MenuTrigger>
            <MenuPopover>
                <MenuList>
                    <MenuItem onClick={() => signOut(instance)}>Sign Out</MenuItem>
                </MenuList>
            </MenuPopover>
        </Menu>
    );
};
