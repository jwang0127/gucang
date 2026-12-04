// Keep the current hash route when moving keyboard focus past the navigation.
document.querySelector('.skip-main').addEventListener('click', event => {
  event.preventDefault();
  const main = document.getElementById('main-content');
  main.focus({ preventScroll: true });
  main.scrollIntoView({ block: 'start' });
});

const navigationButton = document.querySelector('.nav-toggle');
if (navigationButton) {
  const navigation = document.getElementById('business-nav');
  const resources = document.querySelector('.resource-menu');
  const narrowScreen = matchMedia('(max-width: 950px)');
  const closeNavigation = () => navigationButton.setAttribute('aria-expanded', 'false');
  navigationButton.hidden = false;
  navigationButton.addEventListener('click', () => {
    resources.open = false;
    navigationButton.setAttribute('aria-expanded', String(navigationButton.getAttribute('aria-expanded') !== 'true'));
  });
  navigation.addEventListener('click', event => {
    if (event.target.closest('a') && narrowScreen.matches) {
      closeNavigation();
      navigationButton.focus();
    }
  });
  narrowScreen.addEventListener('change', closeNavigation);
  document.addEventListener('click', event => {
    if (!resources.contains(event.target)) resources.open = false;
    if (!navigation.contains(event.target) && !navigationButton.contains(event.target)) closeNavigation();
  });
  document.addEventListener('keydown', event => {
    if (event.key !== 'Escape') return;
    if (resources.open) {
      resources.open = false;
      resources.querySelector('summary').focus();
    } else if (navigationButton.getAttribute('aria-expanded') === 'true') {
      closeNavigation();
      navigationButton.focus();
    }
  });
}
