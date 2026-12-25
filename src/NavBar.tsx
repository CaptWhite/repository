// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// <NavBarSnippet>
import { NavLink as RouterNavLink, useLocation } from 'react-router-dom';
import {
  Container,
  Dropdown,
  Navbar,
  Nav,
  NavDropdown,
  NavItem
} from 'react-bootstrap';
import { AuthenticatedTemplate, UnauthenticatedTemplate } from '@azure/msal-react';

import { AppUser, useAppContext } from './AppContext';
import { tabs } from './Tabs';

interface UserAvatarProps {
  user: AppUser
};

function UserAvatar(props: UserAvatarProps) {
  // If a user avatar is available, return an img tag with the pic
  return <img
    src={props.user.avatar || '/images/no-profile-photo.png'} alt="user"
    className="rounded-circle align-self-center mr-2"
    style={{ width: '32px' }}></img>;
}

export default function NavBar() {
  const app = useAppContext();
  const location = useLocation();
  const user = app.user || { displayName: '', email: '' };
  const useResourceMenu = tabs.length > 6;
  const activeTab = tabs.find(tab => location.pathname === tab.navigation);

  return (
    <Navbar className="app-navbar" variant="dark" expand="lg" fixed="top">
      <Container>
        <Navbar.Brand as={RouterNavLink} to="/" className="app-brand">
          <span className="app-brand-mark">RG</span>
          <span>Repository</span>
        </Navbar.Brand>
        <Navbar.Toggle aria-controls="main-navigation" />
        <Navbar.Collapse id="main-navigation">
          <Nav className="app-primary-nav me-auto" navbar>
            <NavItem>
              <RouterNavLink to="/" className="nav-link">Home</RouterNavLink>
            </NavItem>
            <AuthenticatedTemplate>
              {useResourceMenu ? (
                <NavDropdown
                  title={activeTab?.displayName || 'Recursos'}
                  id="resources-dropdown"
                  className="app-resource-dropdown"
                >
                  {tabs.map(tab => (
                    <NavDropdown.Item
                      key={String(tab.id)}
                      as={RouterNavLink}
                      to={tab.navigation}
                      active={location.pathname === tab.navigation}
                    >
                      {tab.displayName}
                    </NavDropdown.Item>
                  ))}
                </NavDropdown>
              ) : tabs.map(tab => (
                <NavItem key={String(tab.id)}>
                  <RouterNavLink to={tab.navigation} className="nav-link">
                    {tab.displayName}
                  </RouterNavLink>
                </NavItem>
              ))}
            </AuthenticatedTemplate>
          </Nav>
          <Nav className="app-secondary-nav ms-auto align-items-lg-center" navbar>
            <NavItem>
              <Nav.Link href="https://developer.microsoft.com/graph/docs/concepts/overview" target="_blank" rel="noreferrer">
                Documentación ↗
              </Nav.Link>
            </NavItem>
            <AuthenticatedTemplate>
              <NavDropdown title={<UserAvatar user={user} />} id="user-dropdown" align="end">
                <h5 className="dropdown-item-text mb-0">{user.displayName}</h5>
                <p className="dropdown-item-text text-muted mb-0">{user.email}</p>
                <Dropdown.Divider />
                <Dropdown.Item onClick={app.signOut!}>Sign Out</Dropdown.Item>
              </NavDropdown>
            </AuthenticatedTemplate>
            <UnauthenticatedTemplate>
              <NavItem>
                <Nav.Link
                  onClick={app.signIn!}>Sign In</Nav.Link>
              </NavItem>
            </UnauthenticatedTemplate>
          </Nav>
        </Navbar.Collapse>
      </Container>
    </Navbar>
  );
}
// </NavBarSnippet>
